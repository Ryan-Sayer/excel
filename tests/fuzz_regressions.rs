//! Inputs the fuzzer (fuzz/) found that crashed the crate. Each must now give a result or an error,
//! never a panic. They grew from made-up seed workbooks, so they hold no real data.

use excel::{Editor, TableAppend, Workbook};

/// What the fuzz targets do with a whole workbook: read it every way, then edit it and read it again.
fn read_and_edit(bytes: Vec<u8>) {
    if let Ok(book) = Workbook::from_bytes(bytes.clone()) {
        let sheets: Vec<String> = book.sheets().iter().map(|s| s.name.clone()).collect();
        for name in &sheets {
            if let Ok(mut rows) = book.rows(name) {
                while let Ok(Some(row)) = rows.next_row() {
                    let _ = row.cells().count();
                }
            }
            let _ = book.range(name).map(|r| r.cells().count());
            let _ = book.range_with_formulas(name).map(|r| r.height());
            let _ = book.merged_cells(name);
        }
        let sheet = book.sheets().iter().find(|s| s.is_worksheet()).map(|s| s.name.clone());
        let table = book.tables().ok().and_then(|t| t.into_iter().next());
        if let (Some(sheet), Ok(mut ed)) = (sheet, Editor::from_bytes(bytes)) {
            let _ = ed.set_cell(&sheet, 3, 2, "edited");
            let _ = ed.set_cell(&sheet, 0, 0, 12.5);
            if let Some(t) = table
                && let Some(col) = t.columns.first()
            {
                let _ = ed.append(&t.name, TableAppend::new().set(&col.name, 1.0));
            }
            if let Ok(out) = ed.to_bytes() {
                let _ = Workbook::from_bytes(out).map(|b| b.sheets().len());
            }
        }
    }
}

#[test]
fn formula_cut_off_after_a_spill_reference() {
    let text = String::from_utf8_lossy(include_bytes!("fuzz/formula-1")).into_owned();
    let stored = excel::formula::to_file(&text, None);
    let _ = excel::formula::to_display(&stored.text);
    let _ = excel::formula::to_file(&text, Some("Table1"));
}

#[test]
fn edit_1() {
    read_and_edit(include_bytes!("fuzz/edit-1.xlsx").to_vec());
}

#[test]
fn formula_2() {
    let text = String::from_utf8_lossy(include_bytes!("fuzz/formula-2")).into_owned();
    let stored = excel::formula::to_file(&text, None);
    let _ = excel::formula::to_display(&stored.text);
    let _ = excel::formula::to_file(&text, Some("Table1"));
    let _ = excel::formula::to_display(&text);
}

#[test]
fn edit_2() {
    read_and_edit(include_bytes!("fuzz/edit-2.xlsx").to_vec());
}
