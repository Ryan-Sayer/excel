//! Turning the one-byte text of an Excel 5.0/95 file into Unicode. A BIFF5 workbook holds its text in
//! the code page named by its `CODEPAGE` record. Windows-1252 (Western European, also Afrikaans and
//! English), 1250 (Central European) and 1251 (Cyrillic) are decoded exactly; any other code page is
//! read as Windows-1252, so plain ASCII is always right and accented letters may not be.

/// Windows-1252, 0x80 to 0x9F. The five bytes it leaves undefined stay as the control character.
const CP1252: [char; 32] = [
    '\u{20AC}', '\u{81}', '\u{201A}', '\u{0192}', '\u{201E}', '\u{2026}', '\u{2020}', '\u{2021}', '\u{02C6}', '\u{2030}', '\u{0160}',
    '\u{2039}', '\u{0152}', '\u{8D}', '\u{017D}', '\u{8F}', '\u{90}', '\u{2018}', '\u{2019}', '\u{201C}', '\u{201D}', '\u{2022}',
    '\u{2013}', '\u{2014}', '\u{02DC}', '\u{2122}', '\u{0161}', '\u{203A}', '\u{0153}', '\u{9D}', '\u{017E}', '\u{0178}',
];

/// Windows-1250, 0x80 to 0xFF.
const CP1250: [char; 128] = [
    '\u{20AC}', '\u{81}', '\u{201A}', '\u{83}', '\u{201E}', '\u{2026}', '\u{2020}', '\u{2021}', '\u{88}', '\u{2030}', '\u{0160}',
    '\u{2039}', '\u{015A}', '\u{0164}', '\u{017D}', '\u{0179}', '\u{90}', '\u{2018}', '\u{2019}', '\u{201C}', '\u{201D}', '\u{2022}',
    '\u{2013}', '\u{2014}', '\u{98}', '\u{2122}', '\u{0161}', '\u{203A}', '\u{015B}', '\u{0165}', '\u{017E}', '\u{017A}', '\u{A0}',
    '\u{02C7}', '\u{02D8}', '\u{0141}', '\u{A4}', '\u{0104}', '\u{A6}', '\u{A7}', '\u{A8}', '\u{A9}', '\u{015E}', '\u{AB}', '\u{AC}',
    '\u{AD}', '\u{AE}', '\u{017B}', '\u{B0}', '\u{B1}', '\u{02DB}', '\u{0142}', '\u{B4}', '\u{B5}', '\u{B6}', '\u{B7}', '\u{B8}',
    '\u{0105}', '\u{015F}', '\u{BB}', '\u{013D}', '\u{02DD}', '\u{013E}', '\u{017C}', '\u{0154}', '\u{C1}', '\u{C2}', '\u{0102}', '\u{C4}',
    '\u{0139}', '\u{0106}', '\u{C7}', '\u{010C}', '\u{C9}', '\u{0118}', '\u{CB}', '\u{011A}', '\u{CD}', '\u{CE}', '\u{010E}', '\u{0110}',
    '\u{0143}', '\u{0147}', '\u{D3}', '\u{D4}', '\u{0150}', '\u{D6}', '\u{D7}', '\u{0158}', '\u{016E}', '\u{DA}', '\u{0170}', '\u{DC}',
    '\u{DD}', '\u{0162}', '\u{DF}', '\u{0155}', '\u{E1}', '\u{E2}', '\u{0103}', '\u{E4}', '\u{013A}', '\u{0107}', '\u{E7}', '\u{010D}',
    '\u{E9}', '\u{0119}', '\u{EB}', '\u{011B}', '\u{ED}', '\u{EE}', '\u{010F}', '\u{0111}', '\u{0144}', '\u{0148}', '\u{F3}', '\u{F4}',
    '\u{0151}', '\u{F6}', '\u{F7}', '\u{0159}', '\u{016F}', '\u{FA}', '\u{0171}', '\u{FC}', '\u{FD}', '\u{0163}', '\u{02D9}',
];

/// Windows-1251, 0x80 to 0xBF. Bytes 0xC0 to 0xFF are the letters А to я in order.
const CP1251: [char; 64] = [
    '\u{0402}', '\u{0403}', '\u{201A}', '\u{0453}', '\u{201E}', '\u{2026}', '\u{2020}', '\u{2021}', '\u{20AC}', '\u{2030}', '\u{0409}',
    '\u{2039}', '\u{040A}', '\u{040C}', '\u{040B}', '\u{040F}', '\u{0452}', '\u{2018}', '\u{2019}', '\u{201C}', '\u{201D}', '\u{2022}',
    '\u{2013}', '\u{2014}', '\u{98}', '\u{2122}', '\u{0459}', '\u{203A}', '\u{045A}', '\u{045C}', '\u{045B}', '\u{045F}', '\u{A0}',
    '\u{040E}', '\u{045E}', '\u{0408}', '\u{A4}', '\u{0490}', '\u{A6}', '\u{A7}', '\u{0401}', '\u{A9}', '\u{0404}', '\u{AB}', '\u{AC}',
    '\u{AD}', '\u{AE}', '\u{0407}', '\u{B0}', '\u{B1}', '\u{0406}', '\u{0456}', '\u{0491}', '\u{B5}', '\u{B6}', '\u{B7}', '\u{0451}',
    '\u{2116}', '\u{0454}', '\u{BB}', '\u{0458}', '\u{0405}', '\u{0455}', '\u{0457}',
];

/// The characters of `bytes` in code page `codepage`, added to `out`.
pub(super) fn decode(codepage: u16, bytes: &[u8], out: &mut String) {
    out.reserve(bytes.len());
    for &b in bytes {
        out.push(match (codepage, b) {
            (_, 0..=0x7F) => char::from(b),
            (1250, _) => CP1250[usize::from(b) - 0x80],
            (1251, 0x80..=0xBF) => CP1251[usize::from(b) - 0x80],
            (1251, _) => char::from_u32(0x0410 + u32::from(b) - 0xC0).unwrap_or('\u{FFFD}'),
            (_, 0x80..=0x9F) => CP1252[usize::from(b) - 0x80],
            _ => char::from(b),
        });
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn text(cp: u16, bytes: &[u8]) -> String {
        let mut s = String::new();
        decode(cp, bytes, &mut s);
        s
    }

    #[test]
    fn tables_have_the_right_size_and_spot_checks() {
        // 1252: euro, e-acute, a-umlaut.
        assert_eq!(text(1252, &[0x80, 0xE9, 0xE4, b'x']), "\u{20AC}\u{E9}\u{E4}x");
        // 1250: s-caron, l-stroke, o-double-acute.
        assert_eq!(text(1250, &[0x9A, 0xB3, 0xF5]), "\u{161}\u{142}\u{151}");
        // 1251: "Привет", and the two letters outside the A-to-ya run.
        assert_eq!(text(1251, &[0xCF, 0xF0, 0xE8, 0xE2, 0xE5, 0xF2]), "\u{41F}\u{440}\u{438}\u{432}\u{435}\u{442}");
        assert_eq!(text(1251, &[0xA8, 0xB8]), "\u{401}\u{451}");
        // Anything else falls back to 1252.
        assert_eq!(text(932, &[0xE9]), "\u{E9}");
    }
}
