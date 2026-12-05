//! Excel binary workbooks (`.xlsb`). The files in `tests/xlsb/` were made from made-up data: the
//! `source.xlsx` there was written by this crate (see `examples/gen_xlsb_source.rs`) and saved as `.xlsb` by
//! Excel 16, so every cell of each `.xlsb` is checked against the `.xlsx` it came from.
//!
//! - `book.xlsb`: the source, plus a very hidden sheet and a chart sheet.
//! - `date1904.xlsb`: the source with the 1904 date system switched on.
//! - `locked.xlsb`: the source with the password `xlsb-test-pw`.

use excel::{Area, Editor, Error, FileFormat, SheetKind, Value, Visibility, Workbook};

fn file(name: &str) -> Vec<u8> {
    std::fs::read(format!("{}/tests/xlsb/{name}", env!("CARGO_MANIFEST_DIR"))).unwrap()
}

fn book() -> Workbook {
    Workbook::from_bytes(file("book.xlsb")).unwrap()
}

fn source() -> Workbook {
    Workbook::from_bytes(file("source.xlsx")).unwrap()
}

/// The worksheets the source has, whose cells hold results Excel did not change.
const SHEETS: [&str; 5] = ["Data", "Calc", "Merged", "Hidden one", "Q1 \u{3a3} report"];

fn same(a: Value<'_>, b: Value<'_>) -> bool {
    match (a, b) {
        (Value::Number(p), Value::Number(q)) | (Value::Date(p), Value::Date(q)) => (p - q).abs() <= 1e-9 * p.abs().max(1.0),
        _ => a == b,
    }
}

#[test]
fn is_recognised_from_its_contents() {
    let wb = book();
    assert_eq!(wb.format(), FileFormat::Xlsb);
    assert_eq!(FileFormat::Xlsb.extension(), "xlsb");
    assert!(!wb.is_xls());
    assert_eq!(source().format(), FileFormat::Xlsx);
}

#[test]
fn sheet_list_visibility_and_kind() {
    let wb = book();
    let got: Vec<(&str, Visibility, SheetKind)> = wb.sheets().iter().map(|s| (s.name.as_str(), s.visibility, s.kind)).collect();
    use SheetKind::*;
    use Visibility::*;
    assert_eq!(
        got,
        [
            ("Data", Visible, Worksheet),
            ("Calc", Visible, Worksheet),
            ("Formulas", Visible, Worksheet),
            ("Merged", Visible, Worksheet),
            ("Hidden one", Hidden, Worksheet),
            ("Q1 \u{3a3} report", Visible, Worksheet),
            ("Chart one", Visible, Chart),
            ("Very hidden", VeryHidden, Worksheet),
        ]
    );
    assert!(matches!(wb.rows("Chart one").err(), Some(Error::Unsupported(_))));
    assert!(matches!(wb.range("Chart one").err(), Some(Error::Unsupported(_))));
    assert!(matches!(wb.rows("Nope").err(), Some(Error::NoSuchSheet(_))));
    // Names are matched ignoring case, as for an .xlsx.
    assert!(wb.range("data").is_ok());
}

#[test]
fn every_cell_matches_the_xlsx_it_came_from() {
    let (a, b) = (source(), book());
    let mut cells = 0;
    for name in SHEETS {
        let (ra, rb) = (a.range(name).unwrap(), b.range(name).unwrap());
        assert_eq!(ra.area(), rb.area(), "{name}: area");
        let Some(area) = ra.area() else { continue };
        for r in area.first_row..=area.last_row {
            for c in area.first_col..=area.last_col {
                let (va, vb) = (ra.get(r, c), rb.get(r, c));
                let at = excel::cell::cell_name(r, c);
                assert!(same(va, vb), "{name}!{at}: {va:?} vs {vb:?}");
                if va != Value::Empty {
                    cells += 1;
                    // The same number format, spelled the way Excel spells it, and the same idea of "a date".
                    let (fa, fb) = (a.number_format(ra.style(r, c)), b.number_format(rb.style(r, c)));
                    assert_eq!(matches!(va, Value::Date(_)), matches!(vb, Value::Date(_)), "{name}!{at}");
                    if fa != fb {
                        assert_eq!(fb.replace(['"', '\\'], "").replace("  ", " "), fa, "{name}!{at}: format {fa:?} vs {fb:?}");
                    }
                }
            }
        }
    }
    assert!(cells > 50, "{cells}");
}

#[test]
fn values_dates_and_formats() {
    let wb = book();
    let data = wb.range("Data").unwrap();
    assert_eq!(data.get(0, 0), Value::Text("Item"));
    assert_eq!(data.get(1, 0), Value::Text("Pen"));
    assert_eq!(data.get(1, 1), Value::Number(3.0));
    assert_eq!(data.get(1, 2), Value::Number(12.5));
    assert_eq!(data.get(1, 3), Value::Date(46327.0));
    assert_eq!(wb.number_format(data.style(1, 3)).replace('\\', ""), "dd mmm yyyy");
    assert_eq!(data.get(1, 4), Value::Bool(true));
    assert_eq!(data.get(2, 0), Value::Text("Ruler \u{394} \u{fc} \u{1F600}"));
    assert_eq!(data.get(2, 1), Value::Number(1_000_000.0));
    assert_eq!(data.get(2, 3), Value::Date(46327.5));
    assert_eq!(data.get(2, 5).as_str().map(str::len), Some(300));
    assert_eq!(data.get(3, 3), Value::Date(0.75));
    assert_eq!(data.get(4, 1), Value::Number(0.05));
    assert_eq!(wb.number_format(data.style(4, 1)), "0.0%");
    assert_eq!(data.get(4, 2), Value::Number(1e300));
    // Whole numbers at the edge of what a compact number can hold, and past it.
    assert_eq!(data.get(5, 1), Value::Number(536_870_911.0));
    assert_eq!(data.get(5, 2), Value::Number(536_870_912.0));
    assert_eq!(data.get(5, 3), Value::Number(-536_870_912.0));
    assert_eq!(data.get(5, 4), Value::Number(0.000001));
    // A cell with only a format, errors, a gap and a far cell.
    assert_eq!(data.get(6, 1), Value::Empty);
    // `range` leaves out cells with only a format (as for an .xlsx); `rows` lists them.
    let mut rows = wb.rows("Data").unwrap();
    while let Some(row) = rows.next_row().unwrap() {
        if row.index == 6 {
            let cell = row.cell(1).expect("a cell with only a format");
            assert_eq!(cell.value, Value::Empty);
            assert!(wb.number_format(cell.style).contains("#,##0.00"));
        }
    }
    assert_eq!(data.get(6, 2), Value::Error(excel::CellError::NotAvailable));
    assert_eq!(data.get(7, 1), Value::Error(excel::CellError::Null));
    assert_eq!(data.get(20, 0), Value::Text("after a gap"));
    assert_eq!(data.get(5000, 200), Value::Text("far away"));
    assert_eq!(data.get(5001, 4), Value::Number(12345678.9));
    assert!(!wb.is_1904());
}

#[test]
fn the_1904_flag() {
    let wb = Workbook::from_bytes(file("date1904.xlsb")).unwrap();
    assert!(wb.is_1904());
    let data = wb.range("Data").unwrap();
    assert!(matches!(data.get(1, 3), Value::Date(d) if d == 46327.0));
    assert_eq!(excel::date::from_serial(46327.0, true).ymd(), "2030-11-02");
}

#[test]
fn rows_stream_the_same_cells_as_range() {
    let wb = book();
    for name in SHEETS {
        let range = wb.range(name).unwrap();
        let mut rows = wb.rows(name).unwrap();
        let mut last = None;
        let mut seen = 0;
        while let Some(row) = rows.next_row().unwrap() {
            assert!(last.is_none_or(|l| l < row.index), "{name}: rows in order");
            last = Some(row.index);
            assert!(!row.is_empty());
            let mut prev = None;
            for cell in row.cells() {
                assert!(prev.is_none_or(|p| p < cell.col), "{name}: columns in order");
                prev = Some(cell.col);
                assert_eq!(range.get(row.index, cell.col), cell.value, "{name}");
                if cell.value != Value::Empty {
                    assert_eq!(range.style(row.index, cell.col), cell.style);
                    seen += 1;
                }
            }
        }
        assert_eq!(seen, range.cells().count(), "{name}");
    }
    let mut rows = wb.rows("Data").unwrap();
    rows.next_row().unwrap();
    assert_eq!(rows.dimension(), Some(Area::new(0, 0, 5001, 200)));
}

#[test]
fn a_part_of_a_sheet() {
    let wb = book();
    let part = wb.range_in("Data", Area::parse("A2:C3").unwrap()).unwrap();
    assert_eq!((part.height(), part.width()), (2, 3));
    assert_eq!(part.get(1, 0), Value::Text("Pen"));
    assert_eq!(part.get(2, 2), Value::Number(0.1));
    assert_eq!(part.get(0, 0), Value::Empty);
}

#[test]
fn merged_cells() {
    let (a, b) = (source(), book());
    let merged = b.merged_cells("Merged").unwrap();
    assert_eq!(merged.len(), 2);
    assert!(merged.contains(&Area::new(0, 0, 0, 2)) && merged.contains(&Area::new(1, 3, 2, 4)));
    for name in SHEETS {
        let (mut x, mut y) = (a.merged_cells(name).unwrap(), b.merged_cells(name).unwrap());
        x.sort_by_key(|m| (m.first_row, m.first_col));
        y.sort_by_key(|m| (m.first_row, m.first_col));
        assert_eq!(x, y, "{name}");
    }
}

#[test]
fn formulas_read_back_as_the_xlsx_had_them() {
    let (a, b) = (source(), book());
    let mut count = 0;
    for name in ["Calc", "Formulas"] {
        let (ra, rb) = (a.range_with_formulas(name).unwrap(), b.range_with_formulas(name).unwrap());
        let area = ra.area().unwrap();
        for r in area.first_row..=area.last_row {
            for c in area.first_col..=area.last_col {
                let (fa, fb) = (ra.formula(r, c), rb.formula(r, c));
                // The two files spell a few newer functions differently (`IFERROR`, `_xlfn.IFERROR`); as shown, they match.
                assert_eq!(
                    fa.map(excel::formula::to_display),
                    fb.map(excel::formula::to_display),
                    "{name}!{}",
                    excel::cell::cell_name(r, c)
                );
                count += usize::from(fa.is_some());
            }
        }
    }
    assert!(count > 40, "{count}");
    // Results come with the formulas, and `rows` can ask for them too.
    let calc = b.range_with_formulas("Calc").unwrap();
    assert_eq!(calc.get(2, 0), Value::Number(30.0));
    assert_eq!(calc.formula(2, 0), Some("SUM(A1:A2)"));
    assert_eq!(calc.formula(7, 0), Some("Data!B2*2"));
    assert_eq!(calc.get(5, 0), Value::Error(excel::CellError::Div0));
    let mut rows = b.rows("Calc").unwrap().with_formulas(true);
    let mut found = 0;
    while let Some(row) = rows.next_row().unwrap() {
        found += row.cells().filter(|c| c.formula.is_some()).count();
    }
    assert!(found > 10);
    // Without asking, no formula text.
    assert_eq!(b.range("Calc").unwrap().formula(2, 0), None);
}

#[test]
fn defined_names() {
    let wb = book();
    let names: Vec<(&str, &str, Option<usize>)> =
        wb.defined_names().iter().map(|n| (n.name.as_str(), n.formula.as_str(), n.sheet)).collect();
    assert!(names.contains(&("Total", "Calc!$A$3", None)), "{names:?}");
    assert!(names.contains(&("Rate", "0.15", None)));
    assert!(names.contains(&("Local", "Merged!$A$1:$C$1", Some(3))));
    // Excel's own bookkeeping names for newer functions are not listed.
    assert!(names.iter().all(|n| !n.0.starts_with("_xlfn")), "{names:?}");
    assert_eq!(wb.tables().unwrap().len(), 0);
}

#[test]
fn cannot_be_edited() {
    assert!(matches!(Editor::from_bytes(file("book.xlsb")).err(), Some(Error::Unsupported(_))));
}

#[cfg(feature = "encryption")]
#[test]
fn password_protected() {
    let bytes = file("locked.xlsb");
    assert!(matches!(Workbook::from_bytes(bytes.clone()).err(), Some(Error::Encrypted)));
    assert!(matches!(Workbook::from_bytes_with_password(bytes.clone(), "wrong").err(), Some(Error::WrongPassword)));
    let wb = Workbook::from_bytes_with_password(bytes.clone(), "xlsb-test-pw").unwrap();
    assert_eq!(wb.format(), FileFormat::Xlsb);
    assert_eq!(wb.range("Data").unwrap().get(1, 0), Value::Text("Pen"));
    assert!(matches!(Editor::from_bytes_with_password(bytes, "xlsb-test-pw").err(), Some(Error::Unsupported(_))));
}

#[test]
fn damaged_files_are_errors_not_panics() {
    let bytes = file("book.xlsb");
    // Cut short at many places, and with single bytes changed.
    for cut in (0..bytes.len()).step_by(97) {
        let _ = Workbook::from_bytes(bytes[..cut].to_vec()).map(|wb| {
            for s in wb.sheet_names() {
                let _ = wb.range_with_formulas(s);
            }
        });
    }
    for at in (0..bytes.len()).step_by(61) {
        let mut copy = bytes.clone();
        copy[at] ^= 0x5A;
        if let Ok(wb) = Workbook::from_bytes(copy) {
            for s in wb.sheet_names() {
                let _ = wb.range_with_formulas(s).map(|r| r.cells().count());
                let _ = wb.merged_cells(s);
            }
        }
    }
}
