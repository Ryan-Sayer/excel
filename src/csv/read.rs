//! Reading CSV text into the cells of a one-sheet workbook.

use super::decode::{decode, has_utf16_bom};
use super::infer::{Inferred, classify};
use super::parse::{Field, Parser, detect};
use super::{CsvEncoding, CsvOptions};
use crate::error::{Error, Result};
use crate::package::{SheetInfo, SheetKind, Visibility};
use crate::read::{RawCell, SharedStrings, Slot, Styles};
use crate::xls::{XlsBook, XlsRow, XlsSheets};

/// Excel's last row and column, as counts. CSV with more is an error, not cut short.
const MAX_ROWS: u32 = 1_048_576;
const MAX_COLS: usize = 16_384;

/// Reads CSV bytes into a workbook's worth of cells.
pub(crate) fn read_csv(bytes: &[u8], options: &CsvOptions, sheet_name: &str) -> Result<XlsBook> {
    options.validate()?;
    let text = decode(bytes, options.encoding)?;
    book_from_text(&text, options, sheet_name)
}

/// What `Workbook::from_bytes` does with bytes that are not a workbook: read them as CSV if they are
/// readable text with the same number of fields on every one of the first lines (two or more lines).
/// `Ok(None)` for anything else, so the caller can refuse it as before. Text starting with `<` is
/// HTML or XML and is never taken for CSV here.
pub(crate) fn open_auto(bytes: &[u8], looks_like_text: bool) -> Result<Option<XlsBook>> {
    if !looks_like_text && !(has_utf16_bom(bytes) && bytes.len() >= 4) {
        return Ok(None);
    }
    let options = CsvOptions::new();
    let Ok(text) = decode(bytes, CsvEncoding::Auto) else { return Ok(None) };
    if text.trim_start().starts_with('<') || text.contains('\0') {
        return Ok(None);
    }
    match detect(&text, options.quote) {
        Some(d) if d.consistent && d.records >= 2 => {
            let options = options.delimiter(d.delimiter);
            book_from_text(&text, &options, "Sheet1").map(Some)
        }
        _ => Ok(None),
    }
}

/// A sheet name from a file name: Excel's rules (31 characters, none of `[]:*?/\`, no apostrophe at
/// either end), and `Sheet1` if nothing is left.
pub(crate) fn sheet_name_from_stem(stem: &str) -> String {
    let cleaned: String = stem.chars().map(|c| if c.is_control() || "[]:*?/\\".contains(c) { '_' } else { c }).collect();
    let mut name = String::new();
    let mut units = 0;
    for c in cleaned.trim().chars() {
        units += c.len_utf16();
        if units > 31 {
            break;
        }
        name.push(c);
    }
    let name = name.trim_matches('\'').trim().to_string();
    if name.is_empty() { "Sheet1".to_string() } else { name }
}

fn too_big(what: &str) -> Error {
    Error::Invalid(format!("the CSV has {what}, past Excel's limit of 1,048,576 rows by 16,384 columns"))
}

fn book_from_text(text: &str, options: &CsvOptions, sheet_name: &str) -> Result<XlsBook> {
    let delimiter = match options.delimiter {
        Some(d) => d,
        None => detect(text, options.quote).map_or(b',', |d| d.delimiter),
    };
    // Auto-detection can pick a comma in a file that wants a decimal comma: then no decimal comma.
    let decimal_comma = options.decimal_comma && delimiter != b',';
    let mut parser = Parser::new(text, delimiter, options.quote);
    let mut fields: Vec<Field<'_>> = Vec::new();
    let mut data = XlsSheets::default();
    let mut rows: Vec<XlsRow> = Vec::new();
    let mut row: u32 = 0;
    while parser.next_record(&mut fields) {
        let used = fields.iter().rposition(|f| !f.text.is_empty()).map_or(0, |i| i + 1);
        if used > 0 {
            if row >= MAX_ROWS {
                return Err(too_big("more rows"));
            }
            if used > MAX_COLS {
                return Err(too_big("more columns"));
            }
            let mut cells = Vec::with_capacity(used);
            for (col, f) in fields[..used].iter().enumerate() {
                if f.text.is_empty() {
                    continue;
                }
                let inferred = if options.infer_types && !f.quoted { classify(&f.text, decimal_comma) } else { None };
                let slot = match inferred {
                    Some(Inferred::Number(n)) => Slot::Number(n),
                    Some(Inferred::Bool(b)) => Slot::Bool(b),
                    Some(Inferred::Date(n)) => Slot::Date(n),
                    None => {
                        let start = data.text.len();
                        if start + f.text.len() >= u32::MAX as usize {
                            return Err(Error::Invalid("the CSV holds more than 4 GB of text".into()));
                        }
                        data.text.push_str(&f.text);
                        Slot::Inline(start as u32, f.text.len() as u32)
                    }
                };
                cells.push(RawCell { col: col as u16, slot, style: 0, formula: None });
            }
            rows.push(XlsRow { index: row, cells });
        }
        row = row.saturating_add(1);
    }
    data.rows.push(rows);
    data.merges.push(Vec::new());
    let sheets =
        vec![SheetInfo { name: sheet_name.to_string(), visibility: Visibility::Visible, kind: SheetKind::Worksheet, part: "xls:0".into() }];
    Ok(XlsBook { sheets, data, strings: SharedStrings::default(), styles: Styles::default(), date1904: false, names: Vec::new() })
}
