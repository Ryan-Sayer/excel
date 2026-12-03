//! Just the part of the style sheet a reader needs: which cell styles show a number as a date.

use std::collections::HashMap;
use std::sync::Arc;

use crate::error::Result;
use crate::xml::{Event, Reader, local};

#[derive(Debug, Default)]
pub(crate) struct Styles {
    /// For each cell style (`s` on a cell), whether it formats the number as a date or time.
    pub is_date: Vec<bool>,
    /// For each cell style, its number format code. Styles using one format share its text.
    pub formats: Vec<Arc<str>>,
}

/// Excel's built-in number formats that are dates or times.
fn builtin_is_date(id: u32) -> bool {
    matches!(id, 14..=22 | 27..=36 | 45..=47 | 50..=58 | 71..=81)
}

fn builtin_code(id: u32) -> &'static str {
    match id {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "mm-dd-yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => "General",
    }
}

/// Whether a number format code shows dates or times: it has d, m, y, h or s outside quoted text,
/// escapes and colour or condition brackets.
pub(crate) fn code_is_date(code: &str) -> bool {
    let mut chars = code.chars().peekable();
    let mut seen = false;
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                for d in chars.by_ref() {
                    if d == '"' {
                        break;
                    }
                }
            }
            '\\' | '_' | '*' => {
                chars.next();
            }
            '[' => {
                let mut inner = String::new();
                for d in chars.by_ref() {
                    if d == ']' {
                        break;
                    }
                    inner.push(d);
                }
                // [h], [mm], [ss]: elapsed time
                let lower = inner.to_ascii_lowercase();
                if !lower.is_empty() && lower.chars().all(|c| matches!(c, 'h' | 'm' | 's')) {
                    seen = true;
                }
            }
            ';' => break, // the first section decides
            c if matches!(c.to_ascii_lowercase(), 'd' | 'm' | 'y' | 'h' | 's' | 'e') => {
                // 'e' only counts as the era year when not part of General or an exponent (E+).
                if c.eq_ignore_ascii_case(&'e') && matches!(chars.peek(), Some('+') | Some('-')) {
                    continue;
                }
                seen = true;
            }
            'G' | 'g' if code[..].to_ascii_lowercase().contains("general") => {
                // skip the rest of "General"
                for _ in 0..6 {
                    chars.next();
                }
            }
            _ => {}
        }
    }
    seen
}

impl Styles {
    pub fn parse(bytes: &[u8]) -> Result<Self> {
        let mut r = Reader::new(bytes);
        let mut custom: HashMap<u32, String> = HashMap::new();
        let mut xf_formats: Vec<u32> = Vec::new();
        let mut in_cell_xfs = false;
        loop {
            match r.next() {
                Event::Start(t) | Event::Empty(t) if t.local_name() == b"numFmt" => {
                    let id = t.attr_str(b"numFmtId").and_then(|v| v.parse().ok()).unwrap_or(0);
                    let code = t.attr_str(b"formatCode").unwrap_or_default().into_owned();
                    custom.insert(id, code);
                }
                Event::Start(t) if t.local_name() == b"cellXfs" => in_cell_xfs = true,
                Event::End(name) if local(name) == b"cellXfs" => in_cell_xfs = false,
                Event::Start(t) if in_cell_xfs && t.local_name() == b"xf" => {
                    xf_formats.push(t.attr_str(b"numFmtId").and_then(|v| v.parse().ok()).unwrap_or(0));
                    r.skip_element();
                }
                Event::Empty(t) if in_cell_xfs && t.local_name() == b"xf" => {
                    xf_formats.push(t.attr_str(b"numFmtId").and_then(|v| v.parse().ok()).unwrap_or(0));
                }
                Event::Eof => break,
                _ => {}
            }
        }
        Ok(Self::from_formats(&custom, xf_formats))
    }

    /// The styles, from the custom number formats and each cell style's format number.
    pub fn from_formats(custom: &HashMap<u32, String>, xf_formats: Vec<u32>) -> Self {
        let mut styles = Styles::default();
        // Many styles share a format, and a format code can be long: keep each one once.
        let mut seen: HashMap<u32, (Arc<str>, bool)> = HashMap::new();
        for id in xf_formats {
            let (code, date) = seen
                .entry(id)
                .or_insert_with(|| match custom.get(&id) {
                    Some(code) => (Arc::from(code.as_str()), code_is_date(code)),
                    None => (Arc::from(builtin_code(id)), builtin_is_date(id)),
                })
                .clone();
            styles.is_date.push(date);
            styles.formats.push(code);
        }
        styles
    }

    pub fn is_date(&self, style: u32) -> bool {
        self.is_date.get(style as usize).copied().unwrap_or(false)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn styles_sharing_a_format_share_its_text() {
        // calamine#782: a long format code used by thousands of styles was copied for each.
        let custom = HashMap::from([(164, "0.00".repeat(10_000))]);
        let styles = Styles::from_formats(&custom, vec![164; 5_000]);
        assert!(styles.formats.windows(2).all(|w| Arc::ptr_eq(&w[0], &w[1])));
        assert_eq!(styles.formats[4_999].len(), 40_000);
    }

    #[test]
    fn date_codes() {
        for code in ["mmm yyyy", "dd mmm yyyy", "yyyy-mm-dd", "h:mm", "[h]:mm", "[$-409]d-mmm-yy", "mmm yy"] {
            assert!(code_is_date(code), "{code}");
        }
        for code in ["General", "#,##0.00;[Red]-#,##0.00", "0%", "0.00E+00", "\"days\" 0", "[Red]0.00", "@", "R #,##0.00"] {
            assert!(!code_is_date(code), "{code}");
        }
    }
}
