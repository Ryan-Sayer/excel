//! Escaping text for the XML parts of a workbook being written.

/// Appends text escaped for element content (and for attributes, since quotes are escaped too).
/// Control characters XML forbids go out as Office's `_xHHHH_`.
pub(crate) fn escape_into(out: &mut Vec<u8>, text: &str) {
    escape_office(out, text, false);
}

/// Like [`escape_into`], for an attribute value: a tab or line break must be a character reference,
/// or the XML parser turns it into a space.
pub(crate) fn escape_attr_into(out: &mut Vec<u8>, text: &str) {
    escape_office(out, text, true);
}

/// [`escape_attr_into`] as a string.
pub(crate) fn escape_attr(text: &str) -> String {
    let mut out = Vec::with_capacity(text.len());
    escape_attr_into(&mut out, text);
    String::from_utf8(out).expect("escaping keeps UTF-8")
}

fn escape_office(out: &mut Vec<u8>, text: &str, attr: bool) {
    let bytes = text.as_bytes();
    // 0xEF starts U+F000 to U+FFFF, which holds U+FFFE and U+FFFF, the two XML forbids.
    let needs = bytes.iter().any(|&c| matches!(c, b'&' | b'<' | b'>' | b'"' | b'_' | 0xEF) || c < 0x20);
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
            b'\t' if attr => out.extend_from_slice(b"&#9;"),
            b'\n' if attr => out.extend_from_slice(b"&#10;"),
            b'\t' | b'\n' => out.push(c),
            b'\r' => out.extend_from_slice(b"_x000D_"),
            b'_' if looks_like_ooxml_escape(&bytes[i..]) => out.extend_from_slice(b"_x005F_"),
            c if c < 0x20 => out.extend_from_slice(format!("_x{c:04X}_").as_bytes()),
            0xEF if matches!(bytes.get(i + 1..i + 3), Some([0xBF, 0xBE | 0xBF])) => {
                out.extend_from_slice(if bytes[i + 2] == 0xBE { b"_xFFFE_" } else { b"_xFFFF_" });
                i += 2;
            }
            _ => out.push(c),
        }
        i += 1;
    }
}

/// Text for a name Excel compares with cell text (a table column heading): every control
/// character, line breaks and tabs included, goes out as `_xHHHH_`.
pub(crate) fn escape_strict(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let b = text.as_bytes();
    for (i, ch) in text.char_indices() {
        match ch {
            '\n' => out.push_str("_x000a_"),
            c if c < ' ' || c == '\u{FFFE}' || c == '\u{FFFF}' => out.push_str(&format!("_x{:04X}_", c as u32)),
            '_' if looks_like_ooxml_escape(&b[i..]) => out.push_str("_x005F_"),
            c => out.push(c),
        }
    }
    out
}

/// Escapes for an attribute value or element content where `_xHHHH_` must not be applied (formulas,
/// names, part names). A tab or line break becomes a character reference; other control
/// characters, which XML cannot carry at all, are dropped.
pub(crate) fn escape_plain_into(out: &mut Vec<u8>, text: &str) {
    let bytes = text.as_bytes();
    if !bytes.iter().any(|&c| matches!(c, b'&' | b'<' | b'>' | b'"' | 0xEF) || c < 0x20) {
        out.extend_from_slice(bytes);
        return;
    }
    let mut i = 0;
    while i < bytes.len() {
        match bytes[i] {
            b'&' => out.extend_from_slice(b"&amp;"),
            b'<' => out.extend_from_slice(b"&lt;"),
            b'>' => out.extend_from_slice(b"&gt;"),
            b'"' => out.extend_from_slice(b"&quot;"),
            b'\t' => out.extend_from_slice(b"&#9;"),
            b'\n' => out.extend_from_slice(b"&#10;"),
            b'\r' => out.extend_from_slice(b"&#13;"),
            c if c < 0x20 => {}
            0xEF if matches!(bytes.get(i + 1..i + 3), Some([0xBF, 0xBE | 0xBF])) => i += 2,
            c => out.push(c),
        }
        i += 1;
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
