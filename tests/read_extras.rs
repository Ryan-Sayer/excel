//! Merged cells, sheet kinds, reading from any reader, partial ranges, serde and chrono. Made-up data.

use excel::write::{CellValue, Workbook as Writer};
use excel::{Area, SheetKind, Value, Workbook};

fn sample() -> Vec<u8> {
    let mut wb = Writer::new();
    let id = wb.add_sheet("Sales").unwrap();
    let s = wb.sheet(id);
    for (c, h) in ["Customer", " Amount ", "Count", "Paid", "Note", "When"].iter().enumerate() {
        s.write(0, c as u16, *h, None).unwrap();
    }
    let rows: [(&str, f64, f64, bool, Option<&str>); 3] = [
        ("Acme", 710.49, 3.0, true, Some("first")),
        // Cell text that looks like the XML merged cells hide behind must not confuse them.
        ("<sheetData/> mergeCell ref=\"Z1:Z9\"", 120.0, 1.0, false, None),
        ("Fynbos Tea", 99.5, 12.0, true, Some("  ")),
    ];
    for (i, (name, amount, count, paid, note)) in rows.iter().enumerate() {
        let r = i as u32 + 1;
        s.write(r, 0, *name, None).unwrap().write(r, 1, *amount, None).unwrap();
        s.write(r, 2, *count, None).unwrap().write(r, 3, *paid, None).unwrap();
        if let Some(n) = note {
            s.write(r, 4, *n, None).unwrap();
        }
        s.write(r, 5, CellValue::Date(excel::date::serial_time(2026, 11, 1 + r, 8, 30, 0.0)), None).unwrap();
    }
    // A blank row, then one more.
    s.write(5, 0, "Durban Print", None).unwrap().write(5, 1, "12.5", None).unwrap().write(5, 2, 2.0, None).unwrap();
    s.write(5, 3, "TRUE", None).unwrap();
    s.merge(Area::parse("H1:J1").unwrap()).merge(Area::parse("H3:H6").unwrap());
    wb.to_bytes().unwrap()
}

#[test]
fn merged_cells_and_sheet_kinds() {
    let book = Workbook::from_bytes(sample()).unwrap();
    let merged: Vec<String> = book.merged_cells("Sales").unwrap().iter().map(|a| a.name()).collect();
    assert_eq!(merged, ["H1:J1", "H3:H6"]);
    assert_eq!(book.sheets()[0].kind, SheetKind::Worksheet);
    assert!(book.sheets()[0].is_worksheet());
    assert!(book.merged_cells("Nope").is_err());
}

#[test]
fn reads_from_any_reader_and_part_of_a_sheet() {
    let bytes = sample();
    let book = Workbook::from_reader(std::io::Cursor::new(&bytes)).unwrap();
    let part = book.range_in("Sales", Area::parse("B2:C3").unwrap()).unwrap();
    assert_eq!((part.height(), part.width()), (2, 2));
    assert_eq!(part.at(0, 0), Value::Number(710.49));
    assert_eq!(part.get(2, 2), Value::Number(1.0));
    assert_eq!(part.get(0, 0), Value::Empty, "outside the area");
}

#[cfg(feature = "serde")]
mod serde_rows {
    use super::*;

    #[derive(Debug, serde::Deserialize, PartialEq)]
    struct Sale<'a> {
        #[serde(rename = "Customer")]
        customer: &'a str,
        #[serde(rename = "Amount")]
        amount: f64,
        #[serde(rename = "Count")]
        count: u32,
        #[serde(rename = "Paid")]
        paid: bool,
        #[serde(rename = "Note")]
        note: Option<String>,
        #[serde(rename = "Missing", default)]
        missing: Option<f64>,
    }

    #[test]
    fn rows_into_structs() {
        let book = Workbook::from_bytes(sample()).unwrap();
        let range = book.range("Sales").unwrap();
        let sales: Vec<Sale> = range.deserialize().collect::<excel::Result<_>>().unwrap();
        assert_eq!(sales.len(), 4, "the blank row is skipped");
        assert_eq!(sales[0], Sale { customer: "Acme", amount: 710.49, count: 3, paid: true, note: Some("first".into()), missing: None });
        assert_eq!(sales[1].note, None);
        assert_eq!(sales[2].note, None, "blank text is None");
        assert_eq!((sales[3].amount, sales[3].paid), (12.5, true), "text that reads as a number or TRUE");
    }

    #[test]
    fn rows_into_tuples_and_errors_name_the_place() {
        let book = Workbook::from_bytes(sample()).unwrap();
        let range = book.range_in("Sales", Area::parse("A1:C3").unwrap()).unwrap();
        let rows: Vec<(String, f64, u8)> = range.deserialize().collect::<excel::Result<_>>().unwrap();
        assert_eq!(rows[0], ("Acme".into(), 710.49, 3));

        #[derive(Debug, serde::Deserialize)]
        #[allow(dead_code)]
        struct Wrong {
            #[serde(rename = "Amount")]
            amount: u32,
        }
        let err = book.range("Sales").unwrap().deserialize::<Wrong>().next().unwrap().unwrap_err();
        assert_eq!(err.to_string(), "row 2: column \"Amount\": 710.49 is not a whole number");
    }

    #[test]
    fn streaming_rows() {
        let book = Workbook::from_bytes(sample()).unwrap();
        let mut rows = book.rows("Sales").unwrap();
        let headings = rows.next_row().unwrap().unwrap().headings();
        assert_eq!(headings[1], "Amount");
        let mut names = Vec::new();
        while let Some(row) = rows.next_row().unwrap() {
            let (name, amount): (String, f64) = row.deserialize(&headings[..2]).unwrap();
            names.push((name, amount));
        }
        assert_eq!(names.len(), 4);
        assert_eq!(names[3], ("Durban Print".into(), 12.5));
    }
}

#[cfg(feature = "chrono")]
#[test]
fn chrono_values() {
    let book = Workbook::from_bytes(sample()).unwrap();
    let range = book.range("Sales").unwrap();
    let when = range.get(1, 5);
    assert_eq!(when.as_datetime().unwrap().to_string(), "2026-11-02 08:30:00");
    assert_eq!(when.as_date().unwrap().to_string(), "2026-11-02");
    assert_eq!(when.as_time().unwrap().to_string(), "08:30:00");
    assert_eq!(range.get(0, 0).as_datetime(), None);
}

#[test]
fn cells_lists_only_filled_cells() {
    let book = Workbook::from_bytes(sample()).unwrap();
    let part = book.range_in("Sales", Area::parse("D5:E6").unwrap()).unwrap();
    let cells: Vec<_> = part.cells().collect();
    assert_eq!(cells, [(5, 3, Value::Text("TRUE"))]);
}
