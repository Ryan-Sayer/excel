//! Turning the bytes of a CSV file into text.

use std::borrow::Cow;

use super::CsvEncoding;
use crate::error::{Error, Result};

/// True when the bytes start with a UTF-16 byte order mark.
pub(crate) fn has_utf16_bom(bytes: &[u8]) -> bool {
    bytes.starts_with(&[0xFF, 0xFE]) || bytes.starts_with(&[0xFE, 0xFF])
}

/// The text of a file, without its byte order mark.
pub(crate) fn decode(bytes: &[u8], encoding: CsvEncoding) -> Result<Cow<'_, str>> {
    match encoding {
        CsvEncoding::Auto => {
            if bytes.starts_with(&[0xFF, 0xFE]) {
                return Ok(Cow::Owned(utf16(&bytes[2..], true)));
            }
            if bytes.starts_with(&[0xFE, 0xFF]) {
                return Ok(Cow::Owned(utf16(&bytes[2..], false)));
            }
            let bytes = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF][..]).unwrap_or(bytes);
            Ok(match std::str::from_utf8(bytes) {
                Ok(s) => Cow::Borrowed(s),
                Err(_) => Cow::Owned(windows_1252(bytes)),
            })
        }
        CsvEncoding::Utf8 => {
            let bytes = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF][..]).unwrap_or(bytes);
            std::str::from_utf8(bytes)
                .map(Cow::Borrowed)
                .map_err(|e| Error::Invalid(format!("the file is not valid UTF-8 (at byte {}); try CsvEncoding::Auto", e.valid_up_to())))
        }
        CsvEncoding::Utf16Le => Ok(Cow::Owned(utf16(bytes.strip_prefix(&[0xFF, 0xFE][..]).unwrap_or(bytes), true))),
        CsvEncoding::Utf16Be => Ok(Cow::Owned(utf16(bytes.strip_prefix(&[0xFE, 0xFF][..]).unwrap_or(bytes), false))),
        CsvEncoding::Windows1252 => Ok(Cow::Owned(windows_1252(bytes))),
    }
}

/// UTF-16 to text. A lone surrogate becomes U+FFFD, and a stray last byte is dropped.
fn utf16(bytes: &[u8], little: bool) -> String {
    let units = bytes.as_chunks::<2>().0.iter().map(|&[a, b]| if little { u16::from_le_bytes([a, b]) } else { u16::from_be_bytes([a, b]) });
    char::decode_utf16(units).map(|r| r.unwrap_or('\u{FFFD}')).collect()
}

/// What Windows-1252 puts at 0x80 to 0x9F; the rest of its bytes are the same as Latin-1. The five
/// bytes it leaves unused (0x81, 0x8D, 0x8F, 0x90, 0x9D) become the control characters of the same
/// number, as browsers read them.
const HIGH: [char; 32] = [
    '\u{20AC}', '\u{0081}', '\u{201A}', '\u{0192}', '\u{201E}', '\u{2026}', '\u{2020}', '\u{2021}', '\u{02C6}', '\u{2030}', '\u{0160}',
    '\u{2039}', '\u{0152}', '\u{008D}', '\u{017D}', '\u{008F}', '\u{0090}', '\u{2018}', '\u{2019}', '\u{201C}', '\u{201D}', '\u{2022}',
    '\u{2013}', '\u{2014}', '\u{02DC}', '\u{2122}', '\u{0161}', '\u{203A}', '\u{0153}', '\u{009D}', '\u{017E}', '\u{0178}',
];

fn windows_1252(bytes: &[u8]) -> String {
    bytes
        .iter()
        .map(|&b| match b {
            0x80..=0x9F => HIGH[usize::from(b - 0x80)],
            _ => char::from(b),
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn windows_1252_maps_the_high_block() {
        assert_eq!(windows_1252(b"\x80 \x99 \xE9 \x9F"), "\u{20AC} \u{2122} \u{E9} \u{178}");
        assert_eq!(windows_1252(b"\x81"), "\u{81}");
    }

    #[test]
    fn utf16_both_ways_and_odd_bytes() {
        assert_eq!(utf16(&[b'a', 0, 0x3D, 0xD8, 0x00, 0xDE, b'z'], true), "a\u{1F600}");
        assert_eq!(utf16(&[0, b'a', 0, b'b'], false), "ab");
    }
}
