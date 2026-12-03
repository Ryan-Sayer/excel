//! The shared string table: every distinct text in the workbook, stored once.

use crate::error::Result;
use crate::xml::{Event, Reader, local, unescape, unescape_ooxml};

/// All the shared strings in one buffer, with where each one ends.
#[derive(Debug, Default)]
pub(crate) struct SharedStrings {
    text: String,
    ends: Vec<u32>,
}

impl SharedStrings {
    pub fn parse(bytes: &[u8]) -> Result<Self> {
        let mut r = Reader::new(bytes);
        let mut s = SharedStrings::default();
        if let Some(count) = memchr::memmem::find(bytes, b"uniqueCount=\"").and_then(|i| {
            let rest = &bytes[i + 13..];
            let end = memchr::memchr(b'"', rest)?;
            std::str::from_utf8(&rest[..end]).ok()?.parse::<usize>().ok()
        }) {
            s.ends.reserve(count.min(4_000_000));
        }
        s.text.reserve(bytes.len() / 2);
        loop {
            match r.next() {
                Event::Start(t) if t.local_name() == b"si" => {
                    s.read_item(&mut r);
                    s.ends.push(s.text.len() as u32);
                }
                Event::Empty(t) if t.local_name() == b"si" => s.ends.push(s.text.len() as u32),
                Event::Eof => break,
                _ => {}
            }
        }
        Ok(s)
    }

    /// One `<si>`: plain `<t>`, or rich-text runs `<r><t>` joined. Phonetic guides (`<rPh>`) are left out.
    fn read_item(&mut self, r: &mut Reader<'_>) {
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
                    b"si" => return,
                    _ => {}
                },
                Event::Eof => return,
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

#[cfg(test)]
mod tests {
    use super::*;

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
