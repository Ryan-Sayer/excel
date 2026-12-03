//! What the fuzz targets share: reading a workbook every way the crate offers, an edit round trip,
//! and wrapping loose XML parts in a minimal package. Any panic is a bug; errors are fine.

use excel::{Editor, TableAppend, Workbook};

/// Rows looked at per sheet when streaming, so a fuzzed sheet can't make one run take minutes.
const MAX_ROWS: usize = 20_000;

/// Reads everything: sheets, names, tables, rows (streamed), ranges with and without formulas,
/// merged cells, and serde rows.
pub fn exercise(bytes: Vec<u8>) {
    let Ok(book) = Workbook::from_bytes(bytes) else { return };
    let _ = book.defined_names().len();
    let _ = book.is_1904();
    let _ = book.tables();
    let sheets: Vec<String> = book.sheets().iter().map(|s| s.name.clone()).collect();
    for name in &sheets {
        if let Ok(mut rows) = book.rows(name) {
            let mut seen = 0;
            while let Ok(Some(row)) = rows.next_row() {
                for cell in row.cells() {
                    let _ = cell.value.to_text();
                    let _ = cell.value.as_datetime();
                }
                seen += 1;
                if seen >= MAX_ROWS {
                    break;
                }
            }
        }
        if let Ok(range) = book.range(name) {
            let _ = range.cells().count();
            for row in range.deserialize::<Vec<String>>().take(MAX_ROWS) {
                let _ = row;
            }
        }
        if let Ok(range) = book.range_with_formulas(name)
            && let Some(area) = range.area()
        {
            let _ = range.formula(area.first_row, area.first_col).map(excel::formula::to_display);
        }
        let _ = book.merged_cells(name);
    }
}

/// Edits the workbook (a cell on the first sheet, a row on the first table), saves it in memory,
/// and reads the result.
pub fn edit(bytes: Vec<u8>) {
    let Ok(book) = Workbook::from_bytes(bytes.clone()) else { return };
    let Some(sheet) = book.sheets().iter().find(|s| s.is_worksheet()).map(|s| s.name.clone()) else { return };
    let table = book.tables().ok().and_then(|t| t.into_iter().next());
    drop(book);
    let Ok(mut ed) = Editor::from_bytes(bytes) else { return };
    let _ = ed.set_cell(&sheet, 3, 2, "edited");
    let _ = ed.set_cell(&sheet, 0, 0, 12.5);
    if let Some(t) = table
        && let Some(col) = t.columns.first()
    {
        let _ = ed.append(&t.name, TableAppend::new().set(&col.name, 1.0));
    }
    if let Ok(out) = ed.to_bytes() {
        exercise(out);
    }
}

/// A package of stored (uncompressed) parts, so fuzzed XML reaches the parsers as it is.
pub fn stored_zip(parts: &[(&str, &[u8])]) -> Vec<u8> {
    let mut out = Vec::new();
    let mut central = Vec::new();
    for (name, data) in parts {
        let crc = crc32fast::hash(data);
        let offset = out.len() as u32;
        let header = |sig: u32, central: bool| {
            let mut h = sig.to_le_bytes().to_vec();
            if central {
                h.extend(20u16.to_le_bytes()); // made by
            }
            h.extend(20u16.to_le_bytes()); // needed
            h.extend(0u16.to_le_bytes()); // flags
            h.extend(0u16.to_le_bytes()); // stored
            h.extend(0u32.to_le_bytes()); // time and date
            h.extend(crc.to_le_bytes());
            h.extend((data.len() as u32).to_le_bytes());
            h.extend((data.len() as u32).to_le_bytes());
            h.extend((name.len() as u16).to_le_bytes());
            h.extend(0u16.to_le_bytes()); // extra
            if central {
                h.extend([0u8; 8]); // comment, disk, internal attributes
                h.extend(0u32.to_le_bytes()); // external attributes
                h.extend(offset.to_le_bytes());
            }
            h
        };
        out.extend(header(0x0403_4b50, false));
        out.extend(name.as_bytes());
        out.extend(*data);
        central.extend(header(0x0201_4b50, true));
        central.extend(name.as_bytes());
    }
    let at = out.len() as u32;
    out.extend(&central);
    out.extend(0x0605_4b50u32.to_le_bytes());
    out.extend([0u8; 4]);
    out.extend((parts.len() as u16).to_le_bytes());
    out.extend((parts.len() as u16).to_le_bytes());
    out.extend((central.len() as u32).to_le_bytes());
    out.extend(at.to_le_bytes());
    out.extend(0u16.to_le_bytes());
    out
}

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// A workbook whose sheet, shared strings, styles and (optionally) workbook part are the given XML.
/// The input is the parts in that order, split by 0xFF bytes (which UTF-8 never contains).
pub fn package_from_parts(data: &[u8]) -> Vec<u8> {
    let mut pieces = data.split(|&b| b == 0xFF);
    let sheet = pieces.next().unwrap_or_default();
    let sst = pieces.next().unwrap_or_default();
    let styles = pieces.next().unwrap_or_default();
    let default_workbook = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#
    );
    let workbook = pieces.next().unwrap_or(default_workbook.as_bytes());
    let content_types = r#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"#;
    let root_rels = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#
    );
    let book_rels = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="{REL}/styles" Target="styles.xml"/></Relationships>"#
    );
    stored_zip(&[
        ("[Content_Types].xml", content_types.as_bytes()),
        ("_rels/.rels", root_rels.as_bytes()),
        ("xl/workbook.xml", workbook),
        ("xl/_rels/workbook.xml.rels", book_rels.as_bytes()),
        ("xl/worksheets/sheet1.xml", sheet),
        ("xl/sharedStrings.xml", sst),
        ("xl/styles.xml", styles),
    ])
}
