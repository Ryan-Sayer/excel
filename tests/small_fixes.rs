//! Small fixes from the documentation review: back-to-front areas, editor limits and sheet names,
//! integer conversions, and the writer saving through a temporary file.

use excel::{Area, Error, Workbook};
use excel::{Editor, NewValue};

fn book() -> Vec<u8> {
    let mut w = excel::write::Workbook::new();
    let id = w.add_sheet("Data").unwrap();
    for r in 0..5u32 {
        w.sheet(id).write(r, 0, f64::from(r), None).unwrap();
    }
    w.to_bytes().unwrap()
}

#[test]
fn back_to_front_area_is_refused_not_a_panic() {
    let wb = Workbook::from_bytes(book()).unwrap();
    let area = Area::new(4, 1, 1, 0);
    assert_eq!((area.height(), area.width()), (1, 1));
    assert!(matches!(wb.range_in("Data", area), Err(Error::Invalid(_))));
    assert!(wb.range_in("Data", Area::new(1, 0, 4, 0)).is_ok());
}

#[test]
fn editor_matches_sheet_names_ignoring_case() {
    let mut ed = Editor::from_bytes(book()).unwrap();
    ed.set_cell("data", 0, 1, 7i32).unwrap();
    ed.set_cell("DATA", 1, 1, 8u32).unwrap();
    let wb = Workbook::from_bytes(ed.to_bytes().unwrap()).unwrap();
    let range = wb.range("Data").unwrap();
    assert_eq!(range.get(0, 1), excel::Value::Number(7.0));
    assert_eq!(range.get(1, 1), excel::Value::Number(8.0));
    assert!(matches!(ed.set_cell("Nope", 0, 0, 1i32), Err(Error::NoSuchSheet(_))));
}

#[test]
fn editor_refuses_long_formulas_and_counts_text_in_utf16() {
    let mut ed = Editor::from_bytes(book()).unwrap();
    let long = format!("={}", "1+".repeat(4100) + "1");
    assert!(matches!(ed.set_cell("Data", 0, 2, NewValue::Formula(long)), Err(Error::Invalid(_))));
    // 20,000 emoji are 40,000 UTF-16 units: over Excel's limit.
    let emoji = "😀".repeat(20_000);
    assert!(matches!(ed.set_cell("Data", 0, 2, emoji.as_str()), Err(Error::Invalid(_))));
    let ok = "a".repeat(32_767);
    assert!(ed.set_cell("Data", 0, 2, ok.as_str()).is_ok());
}

#[test]
fn writer_save_leaves_no_temporary_file() {
    let dir = std::env::temp_dir().join(format!("excel-small-fixes-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let path = dir.join("out.xlsx");
    let mut w = excel::write::Workbook::new();
    w.add_sheet("A").unwrap();
    w.save(&path).unwrap();
    let names: Vec<_> = std::fs::read_dir(&dir).unwrap().map(|e| e.unwrap().file_name()).collect();
    assert_eq!(names, vec![std::ffi::OsString::from("out.xlsx")]);
    assert!(Workbook::open(&path).is_ok());
    std::fs::remove_dir_all(&dir).unwrap();
}
