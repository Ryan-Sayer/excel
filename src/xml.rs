//! A small, fast XML pull reader for the XML Office writes (no DTDs, no external entities), and the
//! escaping the writer needs.

use std::borrow::Cow;

use memchr::{memchr, memchr3};

/// One thing found in the XML.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum Event<'a> {
    Start(Tag<'a>),
    Empty(Tag<'a>),
    End(&'a [u8]),
    /// Character data, still escaped.
    Text(&'a [u8]),
    /// A CDATA section's contents, never escaped.
    CData(&'a [u8]),
    Eof,
}

/// An opening or empty tag: its name and its raw attribute text.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct Tag<'a> {
    pub name: &'a [u8],
    pub attrs: &'a [u8],
}

/// The part of a name after any namespace prefix (`x:row` is `row`).
pub(crate) fn local(name: &[u8]) -> &[u8] {
    match memchr(b':', name) {
        Some(i) => &name[i + 1..],
        None => name,
    }
}

impl<'a> Tag<'a> {
    pub fn local_name(&self) -> &'a [u8] {
        local(self.name)
    }

    /// Every attribute as (name, raw value).
    pub fn attrs(&self) -> Attrs<'a> {
        Attrs { rest: self.attrs }
    }

    /// The raw (still escaped) value of an attribute, matched on its local name.
    pub fn attr(&self, key: &[u8]) -> Option<&'a [u8]> {
        self.attrs().find(|(k, _)| local(k) == key).map(|(_, v)| v)
    }

    /// An attribute's value, unescaped.
    pub fn attr_str(&self, key: &[u8]) -> Option<Cow<'a, str>> {
        self.attr(key).map(unescape)
    }
}

pub(crate) struct Attrs<'a> {
    rest: &'a [u8],
}

impl<'a> Iterator for Attrs<'a> {
    type Item = (&'a [u8], &'a [u8]);

    fn next(&mut self) -> Option<Self::Item> {
        let r = self.rest;
        let start = r.iter().position(|b| !b.is_ascii_whitespace())?;
        let eq = start + memchr(b'=', &r[start..])?;
        let key = trim(&r[start..eq]);
        let q_at = eq + 1 + r[eq + 1..].iter().position(|b| !b.is_ascii_whitespace())?;
        let quote = r[q_at];
        if quote != b'"' && quote != b'\'' {
            return None;
        }
        let close = q_at + 1 + memchr(quote, &r[q_at + 1..])?;
        self.rest = &r[close + 1..];
        Some((key, &r[q_at + 1..close]))
    }
}

fn trim(b: &[u8]) -> &[u8] {
    let s = b.iter().position(|c| !c.is_ascii_whitespace()).unwrap_or(b.len());
    let e = b.iter().rposition(|c| !c.is_ascii_whitespace()).map_or(s, |i| i + 1);
    &b[s..e]
}

/// Pulls events from a byte slice.
pub(crate) struct Reader<'a> {
    buf: &'a [u8],
    pos: usize,
}

impl<'a> Reader<'a> {
    pub fn new(buf: &'a [u8]) -> Self {
        Reader { buf, pos: 0 }
    }

    pub fn position(&self) -> usize {
        self.pos
    }

    /// The next event. Malformed input ends the stream rather than looping.
    pub fn next(&mut self) -> Event<'a> {
        loop {
            let b = self.buf;
            if self.pos >= b.len() {
                return Event::Eof;
            }
            if b[self.pos] != b'<' {
                let start = self.pos;
                let end = memchr(b'<', &b[start..]).map_or(b.len(), |i| start + i);
                self.pos = end;
                return Event::Text(&b[start..end]);
            }
            let rest = &b[self.pos..];
            if rest.starts_with(b"<?") {
                self.skip_past(b"?>");
                continue;
            }
            if rest.starts_with(b"<!--") {
                self.skip_past(b"-->");
                continue;
            }
            if rest.starts_with(b"<![CDATA[") {
                let start = self.pos + 9;
                let end = memchr::memmem::find(&b[start..], b"]]>").map_or(b.len(), |i| start + i);
                self.pos = (end + 3).min(b.len());
                return Event::CData(&b[start..end]);
            }
            if rest.starts_with(b"<!") {
                self.skip_past(b">");
                continue;
            }
            if rest.starts_with(b"</") {
                let start = self.pos + 2;
                let Some(close) = memchr(b'>', &b[start..]) else {
                    self.pos = b.len();
                    return Event::Eof;
                };
                self.pos = start + close + 1;
                return Event::End(trim(&b[start..start + close]));
            }
            // An opening tag. Attribute values may hold '>', so step over quoted text.
            let start = self.pos + 1;
            let mut i = start;
            let end = loop {
                match memchr3(b'>', b'"', b'\'', &b[i..]) {
                    None => {
                        self.pos = b.len();
                        return Event::Eof;
                    }
                    Some(j) => {
                        let at = i + j;
                        if b[at] == b'>' {
                            break at;
                        }
                        match memchr(b[at], &b[at + 1..]) {
                            Some(k) => i = at + 1 + k + 1,
                            None => {
                                self.pos = b.len();
                                return Event::Eof;
                            }
                        }
                    }
                }
            };
            self.pos = end + 1;
            let empty = end > start && b[end - 1] == b'/';
            let inner = &b[start..if empty { end - 1 } else { end }];
            let name_end = inner.iter().position(|c| c.is_ascii_whitespace()).unwrap_or(inner.len());
            let tag = Tag { name: &inner[..name_end], attrs: &inner[name_end..] };
            return if empty { Event::Empty(tag) } else { Event::Start(tag) };
        }
    }

    fn skip_past(&mut self, pat: &[u8]) {
        self.pos = match memchr::memmem::find(&self.buf[self.pos..], pat) {
            Some(i) => self.pos + i + pat.len(),
            None => self.buf.len(),
        };
    }

    /// Skips to the end of the element whose start tag was just read.
    pub fn skip_element(&mut self) {
        let mut depth = 1usize;
        loop {
            match self.next() {
                Event::Start(_) => depth += 1,
                Event::End(_) => {
                    depth -= 1;
                    if depth == 0 {
                        return;
                    }
                }
                Event::Eof => return,
                _ => {}
            }
        }
    }

    /// All the text inside the element whose start tag was just read, unescaped and joined.
    pub fn read_text(&mut self) -> String {
        let mut out = String::new();
        let mut depth = 1usize;
        loop {
            match self.next() {
                Event::Text(t) => out.push_str(&unescape(t)),
                Event::CData(t) => out.push_str(&String::from_utf8_lossy(t)),
                Event::Start(_) => depth += 1,
                Event::End(_) => {
                    depth -= 1;
                    if depth == 0 {
                        return out;
                    }
                }
                Event::Eof => return out,
                Event::Empty(_) => {}
            }
        }
    }
}

/// Decodes the five named entities and numeric character references.
pub(crate) fn unescape(raw: &[u8]) -> Cow<'_, str> {
    // XML reads a literal CR LF (or lone CR) as LF; only &#13; or _x000D_ keeps a CR.
    if memchr(b'\r', raw).is_some() {
        let text = String::from_utf8_lossy(raw).replace("\r\n", "\n").replace('\r', "\n");
        return Cow::Owned(unescape(text.as_bytes()).into_owned());
    }
    if memchr(b'&', raw).is_none() {
        return String::from_utf8_lossy(raw);
    }
    let text = String::from_utf8_lossy(raw);
    let mut out = String::with_capacity(text.len());
    let mut rest: &str = &text;
    while let Some(i) = rest.find('&') {
        out.push_str(&rest[..i]);
        rest = &rest[i..];
        let Some(semi) = rest.find(';').filter(|&s| s <= 12) else {
            out.push('&');
            rest = &rest[1..];
            continue;
        };
        let entity = &rest[1..semi];
        let ch = match entity {
            "amp" => Some('&'),
            "lt" => Some('<'),
            "gt" => Some('>'),
            "quot" => Some('"'),
            "apos" => Some('\''),
            _ if entity.starts_with("#x") || entity.starts_with("#X") => {
                u32::from_str_radix(&entity[2..], 16).ok().and_then(char::from_u32)
            }
            _ if entity.starts_with('#') => entity[1..].parse().ok().and_then(char::from_u32),
            _ => None,
        };
        match ch {
            Some(c) => {
                out.push(c);
                rest = &rest[semi + 1..];
            }
            None => {
                out.push('&');
                rest = &rest[1..];
            }
        }
    }
    out.push_str(rest);
    Cow::Owned(out)
}

/// Office escapes characters XML cannot carry as `_xHHHH_` (a literal `_x` is itself written
/// `_x005F_x`). This undoes it.
pub(crate) fn unescape_ooxml(text: Cow<'_, str>) -> Cow<'_, str> {
    if !text.contains("_x") {
        return text;
    }
    let s: &str = &text;
    let mut out = String::with_capacity(s.len());
    let mut i = 0;
    let b = s.as_bytes();
    while i < b.len() {
        if b[i] == b'_'
            && i + 7 <= b.len()
            && b[i + 1] == b'x'
            && b[i + 6] == b'_'
            && let Some(c) = s.get(i + 2..i + 6).and_then(|h| u32::from_str_radix(h, 16).ok()).and_then(char::from_u32)
        {
            out.push(c);
            i += 7;
            continue;
        }
        let ch = s[i..].chars().next().unwrap();
        out.push(ch);
        i += ch.len_utf8();
    }
    Cow::Owned(out)
}

/// Appends text escaped for element content (and for attributes, since quotes are escaped too).
/// Control characters XML forbids go out as Office's `_xHHHH_`.
pub(crate) fn escape_into(out: &mut Vec<u8>, text: &str) {
    let bytes = text.as_bytes();
    let needs = bytes.iter().any(|&c| matches!(c, b'&' | b'<' | b'>' | b'"' | b'_') || c < 0x20);
    if !needs {
        out.extend_from_slice(bytes);
        return;
    }
    let mut i = 0;
    while i < bytes.len() {
        let c = bytes[i];
        match c {
            b'&' => out.extend_from_slice(b"&amp;"),
            b'<' => out.extend_from_slice(b"&lt;"),
            b'>' => out.extend_from_slice(b"&gt;"),
            b'"' => out.extend_from_slice(b"&quot;"),
            b'\t' | b'\n' => out.push(c),
            b'\r' => out.extend_from_slice(b"_x000D_"),
            b'_' if looks_like_ooxml_escape(&bytes[i..]) => out.extend_from_slice(b"_x005F_"),
            c if c < 0x20 => out.extend_from_slice(format!("_x{c:04X}_").as_bytes()),
            _ => out.push(c),
        }
        i += 1;
    }
}

/// Escapes for an attribute value or element content where `_xHHHH_` must not be applied (formulas,
/// names, part names).
pub(crate) fn escape_plain_into(out: &mut Vec<u8>, text: &str) {
    for &c in text.as_bytes() {
        match c {
            b'&' => out.extend_from_slice(b"&amp;"),
            b'<' => out.extend_from_slice(b"&lt;"),
            b'>' => out.extend_from_slice(b"&gt;"),
            b'"' => out.extend_from_slice(b"&quot;"),
            _ => out.push(c),
        }
    }
}

fn looks_like_ooxml_escape(b: &[u8]) -> bool {
    b.len() >= 7 && b[1] == b'x' && b[6] == b'_' && b[2..6].iter().all(u8::is_ascii_hexdigit)
}

pub(crate) fn escape(text: &str) -> String {
    let mut out = Vec::with_capacity(text.len());
    escape_plain_into(&mut out, text);
    String::from_utf8(out).expect("escaping keeps UTF-8")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_tags_text_and_attributes_with_angle_brackets() {
        let xml = br#"<?xml version="1.0"?><!-- note --><x:a b="1 > 0" c='two'><d/>t&amp;u<![CDATA[<raw>]]></x:a>"#;
        let mut r = Reader::new(xml);
        let Event::Start(a) = r.next() else { panic!() };
        assert_eq!(a.local_name(), b"a");
        assert_eq!(a.attr(b"b"), Some(&b"1 > 0"[..]));
        assert_eq!(a.attr(b"c"), Some(&b"two"[..]));
        assert!(matches!(r.next(), Event::Empty(t) if t.name == b"d"));
        assert!(matches!(r.next(), Event::Text(t) if unescape(t) == "t&u"));
        assert!(matches!(r.next(), Event::CData(b"<raw>")));
        assert!(matches!(r.next(), Event::End(b"x:a")));
        assert!(matches!(r.next(), Event::Eof));
    }

    #[test]
    fn office_escapes_round_trip() {
        let mut out = Vec::new();
        escape_into(&mut out, "a\rb_x0041_c<");
        let s = String::from_utf8(out).unwrap();
        assert_eq!(s, "a_x000D_b_x005F_x0041_c&lt;");
        assert_eq!(unescape_ooxml(unescape(s.as_bytes())), "a\rb_x0041_c<");
        assert_eq!(unescape(b"&#65;&#x42;&bogus;"), "AB&bogus;");
    }
}
