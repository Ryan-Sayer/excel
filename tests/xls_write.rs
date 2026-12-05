//! Writing Excel 97-2003 (`.xls`) files, read back with this crate's own reader. The bytes were also
//! opened in real Excel while the writer was built; these tests keep what that showed.

use excel::write::{CellValue, Color, Format, Note, Workbook as Writer};
use excel::{Area, CellError, Error, FileFormat, Value, Visibility, Workbook};

fn write(book: &mut Writer) -> Workbook {
    let bytes = book.to_bytes_as(FileFormat::Xls).unwrap();
    // A compound file starts with these eight bytes.
    assert_eq!(&bytes[..8], [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    let wb = Workbook::from_bytes(bytes).unwrap();
    assert!(wb.is_xls());
    wb
}

fn unsupported(r: Result<Vec<u8>, Error>) -> String {
    match r {
        Err(Error::Unsupported(why)) => why,
        other => panic!("expected Unsupported, got {:?}", other.map(|b| b.len())),
    }
}

#[test]
fn values_round_trip() {
    let mut book = Writer::new();
    let id = book.add_sheet("Data").unwrap();
    let s = book.sheet(id);
    s.write(0, 0, "Name", None).unwrap();
    s.write(0, 1, 12.5, None).unwrap();
    s.write(0, 2, true, None).unwrap();
    s.write(0, 3, CellValue::Error(CellError::NotAvailable), None).unwrap();
    s.write(1, 0, "Zo\u{eb} \u{2713} \u{65e5}\u{672c}", None).unwrap();
    s.write(1, 1, 1_000_000_000.0, None).unwrap();
    s.write(1, 2, -7.0, None).unwrap();
    s.write(1, 3, 0.1, None).unwrap();
    s.write(2, 0, 123_456_789.123_456_78, None).unwrap();
    s.write(2, 1, 0.01, None).unwrap();
    s.write(2, 2, f64::MIN_POSITIVE, None).unwrap();
    s.write(65_535, 255, "last", None).unwrap();
    let wb = write(&mut book);
    assert_eq!(wb.sheet_names(), ["Data"]);
    let r = wb.range("Data").unwrap();
    assert_eq!(r.at(0, 0), Value::Text("Name"));
    assert_eq!(r.at(0, 1), Value::Number(12.5));
    assert_eq!(r.at(0, 2), Value::Bool(true));
    assert_eq!(r.at(0, 3), Value::Error(CellError::NotAvailable));
    assert_eq!(r.at(1, 0), Value::Text("Zo\u{eb} \u{2713} \u{65e5}\u{672c}"));
    assert_eq!(r.at(1, 1), Value::Number(1_000_000_000.0));
    assert_eq!(r.at(1, 2), Value::Number(-7.0));
    assert_eq!(r.at(1, 3), Value::Number(0.1));
    assert_eq!(r.at(2, 0), Value::Number(123_456_789.123_456_78));
    assert_eq!(r.at(2, 1), Value::Number(0.01));
    assert_eq!(r.at(2, 2), Value::Number(f64::MIN_POSITIVE));
    assert_eq!(r.at(65_535, 255), Value::Text("last"));
}

#[test]
fn dates_come_back_as_dates() {
    let mut book = Writer::new();
    let day = book.add_format(Format::new().num_format("dd mmm yyyy hh:mm"));
    let id = book.add_sheet("D").unwrap();
    book.sheet(id).write(0, 0, CellValue::Date(45_366.0), Some(day)).unwrap();
    book.sheet(id).write(1, 0, CellValue::Date(45_366.5), Some(day)).unwrap();
    let wb = write(&mut book);
    let r = wb.range("D").unwrap();
    assert_eq!(r.at(0, 0), Value::Date(45_366.0));
    assert_eq!(r.at(1, 0), Value::Date(45_366.5));
}

#[test]
fn number_formats_survive() {
    let mut book = Writer::new();
    let money = book.add_format(Format::new().num_format("#,##0.00").bold());
    let pct = book.add_format(Format::new().num_format("0.0%"));
    let id = book.add_sheet("F").unwrap();
    book.sheet(id).write(0, 0, 1234.5, Some(money)).unwrap();
    book.sheet(id).write(0, 1, 0.25, Some(pct)).unwrap();
    let wb = write(&mut book);
    let r = wb.range("F").unwrap();
    assert_eq!(r.at(0, 0), Value::Number(1234.5));
    assert_eq!(r.at(0, 1), Value::Number(0.25));
}

#[test]
fn many_long_strings_cross_continue_records() {
    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    let long: String = "abc\u{e9}\u{4e2d}".repeat(3000);
    let narrow = "x".repeat(20_000);
    let s = book.sheet(id);
    s.write(0, 0, long.as_str(), None).unwrap();
    s.write(1, 0, narrow.as_str(), None).unwrap();
    for i in 0..3000u32 {
        s.write(2 + i, 0, format!("row {i} \u{2713}").as_str(), None).unwrap();
        s.write(2 + i, 1, format!("plain {i}").as_str(), None).unwrap();
    }
    let wb = write(&mut book);
    let r = wb.range("S").unwrap();
    assert_eq!(r.at(0, 0), Value::Text(long.as_str()));
    assert_eq!(r.at(1, 0), Value::Text(narrow.as_str()));
    for i in [0usize, 1, 127, 128, 129, 1500, 2999] {
        assert_eq!(r.at(2 + i, 0).to_text(), format!("row {i} \u{2713}"));
        assert_eq!(r.at(2 + i, 1).to_text(), format!("plain {i}"));
    }
}

#[test]
fn a_string_of_the_longest_length_is_kept() {
    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    let text = "q".repeat(32_767);
    book.sheet(id).write(0, 0, text.as_str(), None).unwrap();
    let wb = write(&mut book);
    assert_eq!(wb.range("S").unwrap().at(0, 0), Value::Text(text.as_str()));
}

#[test]
fn merges_hidden_sheets_and_names() {
    let mut book = Writer::new();
    let a = book.add_sheet("First").unwrap();
    let b = book.add_sheet("Second").unwrap();
    book.sheet(a).write(0, 0, "x", None).unwrap();
    book.sheet(a).merge(Area::new(0, 0, 1, 2));
    book.sheet(b).write(0, 0, 5.0, None).unwrap();
    book.sheet(b).hide();
    book.define_name("Five", "=Second!$A$1");
    book.sheet(a).formula(3, 0, "=Five+1", None, 6.0).unwrap();
    let wb = write(&mut book);
    assert_eq!(wb.sheet_names(), ["First", "Second"]);
    assert_eq!(wb.sheets()[0].visibility, Visibility::Visible);
    assert_eq!(wb.sheets()[1].visibility, Visibility::Hidden);
    assert_eq!(wb.merged_cells("First").unwrap(), [Area::new(0, 0, 1, 2)]);
}

#[test]
fn more_than_1026_merges_are_split() {
    let mut book = Writer::new();
    let id = book.add_sheet("M").unwrap();
    for i in 0..2500u32 {
        book.sheet(id).merge(Area::new(i, 0, i, 1));
        book.sheet(id).write(i, 0, f64::from(i), None).unwrap();
    }
    let wb = write(&mut book);
    assert_eq!(wb.merged_cells("M").unwrap().len(), 2500);
}

#[test]
fn formulas_keep_their_cached_results() {
    let mut book = Writer::new();
    let id = book.add_sheet("Calc").unwrap();
    let s = book.sheet(id);
    s.write(0, 0, 10.0, None).unwrap();
    s.write(1, 0, 20.0, None).unwrap();
    s.formula(2, 0, "=SUM(A1:A2)", None, 30.0).unwrap();
    s.formula(3, 0, "=IF(A1>5,\"big\",\"small\")", None, "big").unwrap();
    s.formula(4, 0, "=A1>5", None, true).unwrap();
    s.formula(5, 0, "=1/0", None, CellValue::Error(CellError::Div0)).unwrap();
    s.formula(6, 0, "=CHOOSE(2,\"a\",\"b\",\"c\")&\"!\"", None, "b!").unwrap();
    s.formula(7, 0, "=IFERROR(A1/0,0)+SUMIFS(A1:A2,A1:A2,\">1\")", None, 30.0).unwrap();
    s.formula(8, 0, "=EDATE(DATE(2024,1,31),1)", None, 45_351.0).unwrap();
    let wb = write(&mut book);
    let r = wb.range_with_formulas("Calc").unwrap();
    assert_eq!(r.at(2, 0), Value::Number(30.0));
    assert_eq!(r.at(3, 0), Value::Text("big"));
    assert_eq!(r.at(4, 0), Value::Bool(true));
    assert_eq!(r.at(5, 0), Value::Error(CellError::Div0));
    assert_eq!(r.at(6, 0), Value::Text("b!"));
    assert_eq!(r.at(7, 0), Value::Number(30.0));
    assert_eq!(r.at(8, 0), Value::Number(45_351.0));
}

#[test]
fn formulas_across_sheets_compile() {
    let mut book = Writer::new();
    let a = book.add_sheet("Data").unwrap();
    let b = book.add_sheet("My Sheet").unwrap();
    book.sheet(a).write(0, 0, 4.0, None).unwrap();
    book.sheet(b).write(0, 0, 6.0, None).unwrap();
    book.define_name("Total", "=Data!$A$1");
    let s = book.sheet(a);
    s.formula(1, 0, "='My Sheet'!A1+Data!A1", None, 10.0).unwrap();
    s.formula(2, 0, "=SUM(Data:'My Sheet'!A1)", None, 10.0).unwrap();
    s.formula(3, 0, "=Total*2", None, 8.0).unwrap();
    s.formula(4, 0, "=SUM(A:A)+SUM(1:1)", None, 0.0).unwrap();
    let wb = write(&mut book);
    let r = wb.range("Data").unwrap();
    assert_eq!(r.at(1, 0), Value::Number(10.0));
    assert_eq!(r.at(3, 0), Value::Number(8.0));
}

#[test]
fn formulas_that_cannot_be_encoded_are_refused_by_name() {
    for (text, word) in [
        ("=XLOOKUP(1,A1:A2,B1:B2)", "XLOOKUP"),
        ("=FILTER(A1:A9,A1:A9>1)", "FILTER"),
        ("=LET(x,1,x+1)", "LET"),
        ("=NOTAFUNCTION(1)", "NOTAFUNCTION"),
    ] {
        let mut book = Writer::new();
        let id = book.add_sheet("S").unwrap();
        book.sheet(id).formula(3, 2, text, None, CellValue::Blank).unwrap();
        let why = unsupported(book.to_bytes_as(FileFormat::Xls));
        assert!(why.contains(word), "{text}: {why}");
        assert!(why.contains("C4"), "{text} should name its cell: {why}");
    }
}

#[test]
fn formula_limits_are_refused() {
    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    let deep = format!("{}1{}", "IF(1,".repeat(8), ",2)".repeat(8));
    book.sheet(id).formula(0, 0, &format!("={deep}"), None, CellValue::Blank).unwrap();
    assert!(unsupported(book.to_bytes_as(FileFormat::Xls)).contains("nest"));

    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    let args = vec!["1"; 31].join(",");
    book.sheet(id).formula(0, 0, &format!("=SUM({args})"), None, CellValue::Blank).unwrap();
    assert!(!unsupported(book.to_bytes_as(FileFormat::Xls)).is_empty());
}

#[test]
fn cells_past_the_old_limits_are_refused() {
    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    book.sheet(id).write(65_536, 0, 1.0, None).unwrap();
    let why = unsupported(book.to_bytes_as(FileFormat::Xls));
    assert!(why.contains("65,536") || why.contains("65536"), "{why}");

    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    book.sheet(id).write(0, 256, 1.0, None).unwrap();
    assert!(unsupported(book.to_bytes_as(FileFormat::Xls)).contains("column IV"));
}

#[test]
fn features_the_format_cannot_hold_are_refused_and_named() {
    let mut book = Writer::new();
    let id = book.add_sheet("Notes").unwrap();
    book.sheet(id).write(0, 0, 1.0, None).unwrap();
    book.sheet(id).note(0, 0, Note::new("hello")).unwrap();
    let why = unsupported(book.to_bytes_as(FileFormat::Xls));
    assert!(why.contains("Notes") && why.contains(".xls"), "{why}");

    let mut book = Writer::new();
    let id = book.add_sheet("Filtered").unwrap();
    book.sheet(id).write(0, 0, 1.0, None).unwrap();
    book.sheet(id).autofilter(Area::new(0, 0, 5, 2));
    let why = unsupported(book.to_bytes_as(FileFormat::Xls));
    assert!(why.contains("Filtered"), "{why}");
}

#[test]
fn a_refused_workbook_can_be_fixed_and_written() {
    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    book.sheet(id).formula(0, 0, "=XLOOKUP(1,A1:A2,B1:B2)", None, CellValue::Blank).unwrap();
    assert!(book.to_bytes_as(FileFormat::Xls).is_err());
    // The refusal did not use up the workbook: replace the formula and write again.
    book.sheet(id).formula(0, 0, "=LOOKUP(1,A1:A2,B1:B2)", None, CellValue::Blank).unwrap();
    let bytes = book.to_bytes_as(FileFormat::Xls).unwrap();
    assert!(Workbook::from_bytes(bytes).is_ok());
}

#[test]
fn a_workbook_is_written_once() {
    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    book.sheet(id).write(0, 0, 1.0, None).unwrap();
    book.to_bytes_as(FileFormat::Xls).unwrap();
    assert!(book.to_bytes_as(FileFormat::Xls).is_err());
}

#[test]
fn an_empty_workbook_still_opens() {
    let mut book = Writer::new();
    let wb = write(&mut book);
    assert_eq!(wb.sheet_names(), ["Sheet1"]);
}

#[test]
fn tab_colours_and_properties_are_accepted() {
    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    book.sheet(id).write(0, 0, 1.0, None).unwrap();
    book.sheet(id).set_tab_color(Color::hex("#123456"));
    book.set_title("A title").set_author("An author").set_company("A company");
    let wb = write(&mut book);
    assert_eq!(wb.range("S").unwrap().at(0, 0), Value::Number(1.0));
}

#[test]
fn many_formats_and_colours_are_written() {
    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    for i in 0..300u32 {
        let c = format!("#{:02X}{:02X}{:02X}", (i * 7) % 256, (i * 13) % 256, (i * 29) % 256);
        let f = book.add_format(
            Format::new()
                .fill(Color::hex(&c))
                .font_color(Color::hex("#102030"))
                .num_format(&format!("0.{}", "0".repeat((i % 6) as usize + 1))),
        );
        book.sheet(id).write(i, 0, f64::from(i), Some(f)).unwrap();
    }
    let wb = write(&mut book);
    assert_eq!(wb.range("S").unwrap().at(299, 0), Value::Number(299.0));
}

#[test]
fn a_big_sheet_goes_through_the_larger_sectors() {
    let mut book = Writer::new();
    let id = book.add_sheet("Big").unwrap();
    for r in 0..60_000u32 {
        for c in 0..10u16 {
            book.sheet(id).write(r, c, f64::from(r) * 10.0 + f64::from(c) + 0.5, None).unwrap();
        }
    }
    let wb = write(&mut book);
    let r = wb.range("Big").unwrap();
    assert_eq!(r.height(), 60_000);
    assert_eq!(r.at(59_999, 9), Value::Number(59_999.0 * 10.0 + 9.5));
}

#[test]
fn written_formulas_read_back_as_the_same_text() {
    // The writer compiles formula text to BIFF8 tokens; the reader turns the tokens back into text.
    let formulas = [
        "SUM(A1:A3)",
        "$A$1*2+B$2/C3",
        "IF(A1>5,\"big\",\"small\")",
        "ROUND(AVERAGE(A1:A3),2)",
        "VLOOKUP(A1,Other!$A$1:$B$10,2,FALSE)",
        "'Sheet With Space'!A1+1",
        "SUM(A:A)",
        "COUNTIFS(A1:A3,\">1\",B1:B3,\"<5\")",
        "IFERROR(1/0,0)",
        "-A1%",
        "A1&\" units\"",
        "TotalUnits*2",
        "SUM(Other:Other2!A1)",
    ];
    let mut book = Writer::new();
    let data = book.add_sheet("Data").unwrap();
    book.add_sheet("Other").unwrap();
    book.add_sheet("Other2").unwrap();
    book.add_sheet("Sheet With Space").unwrap();
    book.define_name("TotalUnits", "=Data!$A$1:$A$3");
    let s = book.sheet(data);
    for row in 0..3 {
        s.write(row, 0, f64::from(row + 1), None).unwrap().write(row, 1, f64::from(row + 2), None).unwrap();
    }
    for (i, f) in formulas.iter().enumerate() {
        s.formula(10 + i as u32, 0, &format!("={f}"), None, 0.0).unwrap();
    }
    let wb = write(&mut book);
    let range = wb.range_with_formulas("Data").unwrap();
    for (i, f) in formulas.iter().enumerate() {
        assert_eq!(range.formula(10 + i as u32, 0), Some(*f), "formula {i}");
    }
    assert!(wb.defined_names().iter().any(|n| n.name == "TotalUnits"));
}
