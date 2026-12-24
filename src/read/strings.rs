//! The shared string table: every distinct text in the workbook, stored once.

use crate::error::Result;
use crate::xml::{Event, Reader, local, unescape, unescape_ooxml};

/// All the shared strings in one buffer, with where each one ends.
#[derive(Debug, Default)]
pub(crate) struct SharedStrings {
    text: String,
    ends: Vec<u32>,
}

/// A table bigger than this is parsed in pieces of this size, on every core.
const PIECE: usize = 1 << 19;

impl SharedStrings {
    pub fn parse(bytes: &[u8]) -> Result<Self> {
        if bytes.len() > PIECE * 2
            && let Some(table) = Self::parse_apart(bytes)
        {
            return Ok(table);
        }
        Ok(Self::parse_run(bytes).0)
    }

    /// Cuts the table between items and parses the pieces at the same time. `None` when it can't tell
    /// for certain where items start: a namespace prefix, a comment or CDATA section, which can hold
    /// anything, or a damaged table with an item still open at a cut.
    fn parse_apart(bytes: &[u8]) -> Option<Self> {
        let between = memchr::memmem::Finder::new(b"</si><si>");
        let mut cuts = vec![0];
        while bytes.len() - cuts[cuts.len() - 1] > PIECE {
            let from = cuts[cuts.len() - 1] + PIECE;
            match between.find(&bytes[from..]) {
                Some(i) => cuts.push(from + i + 5),
                None => break,
            }
        }
        cuts.push(bytes.len());
        let pieces = crate::zip::par_map(cuts.len() - 1, |i| {
            let piece = &bytes[cuts[i]..cuts[i + 1]];
            if memchr::memmem::find(piece, b"<!").is_some() {
                return None;
            }
            let (table, closed) = Self::parse_run(piece);
            (closed || i + 2 == cuts.len()).then_some(table)
        });
        let pieces: Vec<SharedStrings> = pieces.into_iter().collect::<Option<_>>()?;
        let mut all = SharedStrings {
            text: String::with_capacity(pieces.iter().map(|p| p.text.len()).sum()),
            ends: Vec::with_capacity(pieces.iter().map(|p| p.ends.len()).sum()),
        };
        for p in pieces {
            let base = all.text.len() as u32;
            all.text.push_str(&p.text);
            all.ends.extend(p.ends.iter().map(|e| base.wrapping_add(*e)));
        }
        Some(all)
    }

    /// Reads the items in a run of XML, and says whether the run ended just as an item did.
    fn parse_run(bytes: &[u8]) -> (Self, bool) {
        let mut r = Reader::new(bytes);
        let mut s = SharedStrings::default();
        // Where the last item ended.
        let mut closed = 0;
        if let Some(count) = memchr::memmem::find(bytes, b"uniqueCount=\"").and_then(|i| {
            let rest = &bytes[i + 13..];
            let end = memchr::memchr(b'"', rest)?;
            std::str::from_utf8(&rest[..end]).ok()?.parse::<usize>().ok()
        }) {
            s.ends.reserve(count.min(4_000_000));
        }
        s.text.reserve(bytes.len() / 2);
        loop {
            // Nearly every item is `<si><t>text</t></si>` with nothing to undo in the text.
            while let Some((text, len)) = plain_item(&bytes[r.position().min(bytes.len())..]) {
                s.text.push_str(text);
                s.ends.push(s.text.len() as u32);
                r.advance(len);
                closed = r.position();
            }
            match r.next() {
                Event::Start(t) if t.local_name() == b"si" => {
                    if s.read_item(&mut r) {
                        closed = r.position();
                    }
                    s.ends.push(s.text.len() as u32);
                }
                Event::Empty(t) if t.local_name() == b"si" => {
                    s.ends.push(s.text.len() as u32);
                    closed = r.position();
                }
                Event::Eof => break,
                _ => {}
            }
        }
        (s, closed == bytes.len())
    }

    /// One `<si>`: plain `<t>`, or rich-text runs `<r><t>` joined. Phonetic guides (`<rPh>`) are left out.
    /// False if the XML ran out first.
    fn read_item(&mut self, r: &mut Reader<'_>) -> bool {
        let mut in_t = false;
        loop {
            match r.next() {
                Event::Start(t) => match t.local_name() {
                    b"t" => in_t = true,
                    b"rPh" => r.skip_element(),
                    _ => {}
                },
                Event::Text(t) if in_t => {
                    let text = unescape_ooxml(unescape(t));
                    self.text.push_str(&text);
                }
                Event::CData(t) if in_t => self.text.push_str(&String::from_utf8_lossy(t)),
                Event::End(name) => match local(name) {
                    b"t" => in_t = false,
                    b"si" => return true,
                    _ => {}
                },
                Event::Eof => return false,
                _ => {}
            }
        }
    }

    /// Adds the next string (an `.xls` shared string table is read this way).
    pub fn push(&mut self, s: &str) {
        self.text.push_str(s);
        self.ends.push(self.text.len() as u32);
    }

    pub fn get(&self, index: u32) -> Option<&str> {
        let i = index as usize;
        let end = *self.ends.get(i)? as usize;
        let start = if i == 0 { 0 } else { self.ends[i - 1] as usize };
        self.text.get(start..end)
    }

    #[cfg(test)]
    pub fn len(&self) -> usize {
        self.ends.len()
    }
}

/// The text of the item `b` starts with, and the item's length, when it is written the plain way.
#[inline]
fn plain_item(b: &[u8]) -> Option<(&str, usize)> {
    let rest = b.strip_prefix(b"<si><t")?;
    let rest = rest.strip_prefix(b">").or_else(|| rest.strip_prefix(b" xml:space=\"preserve\">"))?;
    // An empty text is left to the reader, which sees no text event for it.
    let raw = &rest[..memchr::memchr3(b'<', b'&', b'\r', rest)?];
    if raw.is_empty() || !rest[raw.len()..].starts_with(b"</t></si>") {
        return None;
    }
    let text = std::str::from_utf8(raw).ok()?;
    // `_x000D_` and the like. An underscore is rare enough to look for by itself first.
    if memchr::memchr(b'_', raw).is_some() && text.contains("_x") {
        return None;
    }
    Some((text, b.len() - rest.len() + raw.len() + 9))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_big_table_reads_the_same_in_pieces() {
        let kinds = [
            "<si><t>plain {}</t></si>",
            "<si><r><t>ri</t></r><r><t>ch {}</t></r></si>",
            "<si><t>a &amp; {}</t></si>",
            "<si/>",
            "<si><t/></si>",
        ];
        let items: String = (0..90_000).map(|i| kinds[i % 7 % 5].replace("{}", &i.to_string())).collect();
        let xml = format!("<sst uniqueCount=\"90000\">{items}</sst>");
        assert!(SharedStrings::parse_apart(xml.as_bytes()).is_some());
        let (apart, whole) = (SharedStrings::parse(xml.as_bytes()).unwrap(), SharedStrings::parse_run(xml.as_bytes()).0);
        assert!(whole.len() == 90_000 && apart.text == whole.text && apart.ends == whole.ends);
        // A quote that never closes runs on into the items after it, over a cut too.
        let open = xml.replacen("<si><r><t>ri", "<si><r><t a=\"ri", 1);
        assert!(SharedStrings::parse_apart(open.as_bytes()).is_none());
        assert_eq!(SharedStrings::parse(open.as_bytes()).unwrap().len(), SharedStrings::parse_run(open.as_bytes()).0.len());
        // Something that looks like the start of an item, but isn't.
        let xml = xml.replacen("plain 77007", "<![CDATA[</si><si>]]>", 1);
        assert!(SharedStrings::parse_apart(xml.as_bytes()).is_none());
        assert_eq!(SharedStrings::parse(xml.as_bytes()).unwrap().len(), 90_000);
    }

    #[test]
    fn plain_rich_and_phonetic() {
        let xml = br#"<sst uniqueCount="3"><si><t>One &amp; two</t></si><si><r><rPr><b/></rPr><t>Bo</t></r><r><t xml:space="preserve">ld </t></r><rPh><t>x</t></rPh></si><si/><si><t>a_x000D_b</t></si></sst>"#;
        let s = SharedStrings::parse(xml).unwrap();
        assert_eq!(s.len(), 4);
        assert_eq!(s.get(0), Some("One & two"));
        assert_eq!(s.get(1), Some("Bold "));
        assert_eq!(s.get(2), Some(""));
        assert_eq!(s.get(3), Some("a\rb"));
        assert_eq!(s.get(4), None);
    }
}
