//! "XML Spreadsheet 2003" (SpreadsheetML), the plain-XML format Excel 2002/2003 saved and that bank,
//! payroll and accounting exports still write, usually with an `.xls` name. Read through the same
//! rows and ranges as an `.xls`: values, dates, merged cells, hidden sheets and number formats.
//! Formulas (written in R1C1 form) and named ranges aren't read.

use std::collections::HashMap;

use super::{XlsBook, XlsRow, XlsSheets};
use crate::cell::{Area, MAX_COL, MAX_ROW};
use crate::cell_error::CellError;
use crate::error::{Error, Result};
use crate::package::{SheetInfo, SheetKind, Visibility};
use crate::read::{RawCell, SharedStrings, Slot, Styles};
use crate::xml::{Event, Reader};

const NAMESPACE: &[u8] = b"urn:schemas-microsoft-com:office:spreadsheet";

/// True when the bytes are an XML Spreadsheet 2003 file.
pub(crate) fn is_xml_spreadsheet(bytes: &[u8]) -> bool {
    let start = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes);
    let start = &start[start.iter().position(|b| !b.is_ascii_whitespace()).unwrap_or(start.len())..];
    (start.starts_with(b"<?xml") || start.starts_with(b"<Workbook") || start.starts_with(b"<ss:Workbook"))
        && memchr::memmem::find(&start[..start.len().min(8192)], NAMESPACE).is_some()
}

/// The format code for one of Excel's named formats, or the code as written.
fn format_code(name: &str) -> &str {
    match name {
        "General" | "General Number" | "Yes/No" | "True/False" | "On/Off" => "General",
        "General Date" => "m/d/yyyy h:mm",
        "Long Date" => "dddd, mmmm dd, yyyy",
        "Medium Date" => "dd-mmm-yy",
        "Short Date" => "m/d/yyyy",
        "Long Time" => "h:mm:ss AM/PM",
        "Medium Time" => "h:mm AM/PM",
        "Short Time" => "h:mm",
        "Currency" => "\"$\"#,##0.00",
        "Euro Currency" => "[$€-2] #,##0.00",
        "Fixed" => "0.00",
        "Standard" => "#,##0.00",
        "Percent" => "0.00%",
        "Scientific" => "0.00E+00",
        other => other,
    }
}

fn bad(why: impl std::fmt::Display) -> Error {
    Error::Unsupported(format!("not a readable XML Spreadsheet 2003 file: {why}"))
}

/// A 1-based index attribute, checked against Excel's limits.
fn index(value: Option<std::borrow::Cow<'_, str>>, limit: u32) -> Option<u32> {
    value?.trim().parse::<u32>().ok().filter(|&n| n >= 1 && n <= limit + 1).map(|n| n - 1)
}

pub(crate) fn read(bytes: &[u8]) -> Result<XlsBook> {
    let text = std::str::from_utf8(bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes)).map_err(|_| bad("it isn't UTF-8"))?;
    let mut r = Reader::new(text.as_bytes());

    // Number formats by style id; style 0 is the default.
    let mut style_ids: HashMap<String, u32> = HashMap::new();
    let mut custom: HashMap<u32, String> = HashMap::new();
    let mut xf_formats: Vec<u32> = vec![0];

    let mut sheets = Vec::new();
    let mut data = XlsSheets::default();
    let mut in_style: Option<String> = None;
    loop {
        match r.next() {
            Event::Start(t) | Event::Empty(t) if t.local_name() == b"Style" => {
                in_style = t.attr_str(b"ID").map(|s| s.into_owned());
                if let Some(id) = &in_style {
                    style_ids.entry(id.clone()).or_insert_with(|| {
                        xf_formats.push(0);
                        xf_formats.len() as u32 - 1
                    });
                }
            }
            Event::Start(t) | Event::Empty(t) if t.local_name() == b"NumberFormat" => {
                if let (Some(id), Some(format)) = (&in_style, t.attr_str(b"Format")) {
                    let index = style_ids[id] as usize;
                    let code = format_code(&format).to_string();
                    if code != "General" {
                        let number = 164 + custom.len() as u32;
                        custom.insert(number, code);
                        xf_formats[index] = number;
                    }
                }
            }
            Event::End(n) if crate::xml::local(n) == b"Style" => in_style = None,
            Event::Start(t) if t.local_name() == b"Worksheet" => {
                let name = t.attr_str(b"Name").map(|s| s.into_owned()).unwrap_or_else(|| format!("Sheet{}", sheets.len() + 1));
                let i = sheets.len();
                let (rows, merges, visibility) = read_worksheet(&mut r, &style_ids, &mut data.text)?;
                data.rows.push(rows);
                data.merges.push(merges);
                sheets.push(SheetInfo { name, visibility, kind: SheetKind::Worksheet, part: format!("xls:{i}") });
            }
            Event::Eof => break,
            _ => {}
        }
    }
    if sheets.is_empty() {
        return Err(bad("it has no worksheets"));
    }
    let styles = Styles::from_formats(&custom, xf_formats);
    // Dates are read from their ISO text into 1900-system serials, whatever the workbook's setting.
    Ok(XlsBook { sheets, data, strings: SharedStrings::default(), styles, date1904: false, names: Vec::new() })
}

fn read_worksheet(r: &mut Reader<'_>, style_ids: &HashMap<String, u32>, text: &mut String) -> Result<(Vec<XlsRow>, Vec<Area>, Visibility)> {
    let mut found: Vec<(u32, RawCell)> = Vec::new();
    let mut merges = Vec::new();
    let mut visibility = Visibility::Visible;
    let mut row: Option<u32> = None;
    let mut next_row = 0u32;
    let mut next_col = 0u32;
    // The cell being read: (column, style, merge across, merge down).
    let mut cell: Option<(u32, u32)> = None;
    let mut depth = 1usize;
    loop {
        match r.next() {
            ev @ (Event::Start(t) | Event::Empty(t)) if t.local_name() == b"Row" => {
                let at = index(t.attr_str(b"Index"), MAX_ROW).unwrap_or(next_row);
                next_row = at.saturating_add(1);
                next_col = 0;
                row = (at <= MAX_ROW).then_some(at);
                if matches!(ev, Event::Start(_)) {
                    depth += 1;
                }
            }
            ev @ (Event::Start(t) | Event::Empty(t)) if t.local_name() == b"Cell" => {
                let is_start = matches!(ev, Event::Start(_));
                let col = index(t.attr_str(b"Index"), u32::from(MAX_COL)).unwrap_or(next_col);
                let across: u32 = t.attr_str(b"MergeAcross").and_then(|v| v.trim().parse().ok()).unwrap_or(0).min(u32::from(MAX_COL));
                let down: u32 = t.attr_str(b"MergeDown").and_then(|v| v.trim().parse().ok()).unwrap_or(0).min(MAX_ROW);
                next_col = col.saturating_add(across).saturating_add(1);
                let style = t.attr_str(b"StyleID").and_then(|id| style_ids.get(id.as_ref()).copied()).unwrap_or(0);
                if let Some(rw) = row
                    && col <= u32::from(MAX_COL)
                {
                    if across > 0 || down > 0 {
                        let last_col = (col + across).min(u32::from(MAX_COL)) as u16;
                        merges.push(Area::new(rw, col as u16, rw.saturating_add(down).min(MAX_ROW), last_col));
                    }
                    cell = Some((col, style));
                }
                if is_start {
                    depth += 1;
                } else {
                    cell = None;
                }
            }
            Event::Start(t) if t.local_name() == b"Data" => {
                let kind = t.attr_str(b"Type").map(|s| s.into_owned()).unwrap_or_default();
                let value = r.read_text();
                if let (Some(rw), Some((col, style))) = (row, cell) {
                    let slot = match kind.as_str() {
                        "Number" => value.trim().parse::<f64>().map_or(Slot::Empty, Slot::Number),
                        "DateTime" => crate::date::parse_iso(value.trim()).map_or(Slot::Empty, Slot::Date),
                        "Boolean" => Slot::Bool(matches!(value.trim(), "1" | "true" | "TRUE")),
                        "Error" => Slot::Error(CellError::from_file(&value)),
                        _ if value.is_empty() => Slot::Empty,
                        _ => {
                            let start = text.len() as u32;
                            text.push_str(&value);
                            Slot::Inline(start, value.len() as u32)
                        }
                    };
                    if slot != Slot::Empty {
                        found.push((rw, RawCell { col: col as u16, slot, style, formula: None }));
                    }
                }
            }
            Event::Start(t) if t.local_name() == b"Visible" => {
                visibility = match r.read_text().trim() {
                    "SheetHidden" => Visibility::Hidden,
                    "SheetVeryHidden" => Visibility::VeryHidden,
                    _ => visibility,
                };
            }
            Event::Start(_) => depth += 1,
            Event::End(n) => {
                if crate::xml::local(n) == b"Cell" {
                    cell = None;
                }
                depth -= 1;
                if depth == 0 {
                    break;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    // Rows can be listed in any order with ss:Index; a later cell in the same place wins.
    found.sort_by_key(|(row, cell)| (*row, cell.col));
    let mut rows: Vec<XlsRow> = Vec::new();
    for (row, cell) in found {
        match rows.last_mut() {
            Some(last) if last.index == row => match last.cells.last_mut() {
                Some(prev) if prev.col == cell.col => *prev = cell,
                _ => last.cells.push(cell),
            },
            _ => rows.push(XlsRow { index: row, cells: vec![cell] }),
        }
    }
    Ok((rows, merges, visibility))
}
