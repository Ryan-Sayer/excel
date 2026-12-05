//! CSV and tab-separated text: reading it as a workbook, and writing ranges and sheets back out.
//! Made-up data only.

use excel::write::{CellValue, Format, Workbook as Writer};
use excel::{CsvEncoding, CsvOptions, CsvQuoting, CsvWriteOptions, DateFormat, Error, FileFormat, LineEnding, Value, Workbook};

fn csv(text: &str) -> Workbook {
    Workbook::from_csv(text, &CsvOptions::new()).unwrap()
}

fn grid(book: &Workbook) -> Vec<Vec<String>> {
    let range = book.range("Sheet1").unwrap();
    range.rows().map(|r| r.iter().map(|v| v.to_text()).collect()).collect()
}

// ---- detection through plain open --------------------------------------------------------------

#[test]
fn from_bytes_reads_clearly_delimited_text() {
    for (text, delim) in [
        ("Name,Amount\r\nAcme,12.5\r\n", ','),
        ("Name;Amount\nAcme;12,5\n", ';'),
        ("Name\tAmount\nAcme\t12.5\n", '\t'),
        ("Name|Amount\nAcme|12.5\n", '|'),
    ] {
        let book = Workbook::from_bytes(text.as_bytes().to_vec()).unwrap();
        assert_eq!(book.format(), FileFormat::Csv, "{delim:?}");
        assert_eq!(book.sheet_names(), ["Sheet1"]);
        let range = book.range("Sheet1").unwrap();
        assert_eq!(range.get(1, 0), Value::Text("Acme"));
        assert_eq!((range.height(), range.width()), (2, 2));
    }
}

#[test]
fn the_old_refusal_cases() {
    // HTML stays refused, with the plain text message.
    for html in [
        "<html><body><table><tr><td>a, b</td></tr>\n<tr><td>c, d</td></tr></table></body></html>",
        "  \n<p>Hello, world</p>\n<p>Yes, no</p>\n",
    ] {
        let err = Workbook::from_bytes(html.as_bytes().to_vec()).err().unwrap();
        assert!(matches!(err, Error::Unsupported(_)));
        assert!(err.to_string().contains("plain text"), "{err}");
    }
    // Text with no clear delimiter, one line, ragged lines and one column are refused too.
    for text in ["just some words\nand more words\n", "a,b,c\n", "a,b\nc\nd,e,f\n", "one\ntwo\nthree\n"] {
        let err = Workbook::from_bytes(text.as_bytes().to_vec()).err().unwrap();
        assert!(err.to_string().contains("plain text"), "{text:?}: {err}");
    }
    // ... but from_csv reads them all.
    assert_eq!(grid(&csv("one\ntwo\nthree\n")), [["one"], ["two"], ["three"]]);
}

#[test]
fn open_reads_a_file_and_open_csv_names_the_sheet() {
    let dir = std::env::temp_dir().join(format!("excel-csv-test-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let path = dir.join("Sales 2026.csv");
    std::fs::write(&path, "Item,Qty\nPen,3\n").unwrap();
    let book = Workbook::open(&path).unwrap();
    assert_eq!(book.sheet_names(), ["Sheet1"]);
    let book = Workbook::open_csv(&path, &CsvOptions::new()).unwrap();
    assert_eq!(book.sheet_names(), ["Sales 2026"]);
    assert_eq!(book.range("Sales 2026").unwrap().get(1, 1), Value::Number(3.0));
    // A name Excel would refuse is made to fit.
    let odd = dir.join("a[1]:b?.csv");
    std::fs::write(&odd, "x,y\n1,2\n").unwrap();
    assert_eq!(Workbook::open_csv(&odd, &CsvOptions::new()).unwrap().sheet_names(), ["a_1__b_"]);
    std::fs::remove_dir_all(&dir).unwrap();
}

#[test]
fn delimiter_detection_respects_quotes() {
    let book = csv("name;note\nx;\"a, b, c\"\ny;\"d, e\"\n");
    assert_eq!(grid(&book), [["name", "note"], ["x", "a, b, c"], ["y", "d, e"]]);
    // An explicit delimiter wins over detection.
    let book = Workbook::from_csv("a,b;c\n1,2;3\n", &CsvOptions::new().delimiter(b';')).unwrap();
    assert_eq!(grid(&book), [["a,b", "c"], ["1,2", "3"]]);
    let book = Workbook::from_csv("a,b;c\n1,2;3\n", &CsvOptions::new().delimiter(b',').auto_delimiter()).unwrap();
    assert_eq!(book.range("Sheet1").unwrap().width(), 2);
}

#[test]
fn bad_options_are_errors() {
    for opts in [
        CsvOptions::new().delimiter(b'\n'),
        CsvOptions::new().delimiter(0xE9),
        CsvOptions::new().delimiter(b'"'),
        CsvOptions::new().quote(b'\r'),
        CsvOptions::new().delimiter(b',').decimal_comma(true),
    ] {
        assert!(matches!(Workbook::from_csv("a,b\n", &opts), Err(Error::Invalid(_))), "{opts:?}");
    }
}

// ---- quoting and shape -------------------------------------------------------------------------

#[test]
fn quoted_fields() {
    let book = csv("a,\"b,c\",\"say \"\"hi\"\"\",\"two\nlines\",\"\"\"\"\r\n1,2,3,4,5\r\n");
    assert_eq!(grid(&book), [["a", "b,c", "say \"hi\"", "two\nlines", "\""], ["1", "2", "3", "4", "5"]]);
}

#[test]
fn line_endings_and_trailing_breaks() {
    for text in ["a,b\r\n1,2\r\n", "a,b\n1,2\n", "a,b\r1,2\r", "a,b\n1,2", "a,b\r\n1,2\r\n\r\n"] {
        assert_eq!(grid(&csv(text)), [["a", "b"], ["1", "2"]], "{text:?}");
    }
}

#[test]
fn ragged_rows_and_empty_fields() {
    let book = csv("a,b,c\n1\n,,3\n4,5,6,7\n");
    let range = book.range("Sheet1").unwrap();
    assert_eq!((range.height(), range.width()), (4, 4));
    assert_eq!(range.get(1, 1), Value::Empty);
    assert_eq!(range.get(2, 0), Value::Empty);
    assert_eq!(range.get(2, 2), Value::Number(3.0));
    assert_eq!(range.get(3, 3), Value::Number(7.0));
}

#[test]
fn blank_lines_keep_their_row_numbers() {
    let book = csv("a,b\n\n\nc,d\n");
    let mut rows = book.rows("Sheet1").unwrap();
    let mut seen = Vec::new();
    while let Some(row) = rows.next_row().unwrap() {
        seen.push(row.index);
    }
    assert_eq!(seen, [0, 3]);
}

#[test]
fn an_empty_file_is_an_empty_sheet() {
    let book = Workbook::from_csv("", &CsvOptions::new()).unwrap();
    assert!(book.range("Sheet1").unwrap().is_empty());
    assert_eq!(book.range("Sheet1").unwrap().to_csv(&CsvWriteOptions::new()), "");
}

#[test]
fn range_in_rows_and_merged_cells_work() {
    let book = csv("a,b,c\n1,2,3\n4,5,6\n");
    let part = book.range_in("Sheet1", excel::Area::parse("B2:C3").unwrap()).unwrap();
    assert_eq!(part.get(1, 1), Value::Number(2.0));
    assert_eq!(part.get(2, 2), Value::Number(6.0));
    assert!(book.merged_cells("Sheet1").unwrap().is_empty());
    assert!(book.tables().unwrap().is_empty());
    let mut rows = book.rows("Sheet1").unwrap();
    assert_eq!(rows.next_row().unwrap().unwrap().get(2), Value::Text("c"));
    assert!(Workbook::from_csv("a,b\n", &CsvOptions::new()).unwrap().range("nope").is_err());
    // Names match without regard to case, as for every workbook.
    assert!(book.range("SHEET1").is_ok());
}

// ---- encodings ---------------------------------------------------------------------------------

#[test]
fn utf8_with_and_without_a_bom() {
    let plain = "Naam,Prys\nCafé,€5\n";
    for bytes in [plain.as_bytes().to_vec(), [&[0xEF, 0xBB, 0xBF][..], plain.as_bytes()].concat()] {
        let book = Workbook::from_csv(&bytes, &CsvOptions::new()).unwrap();
        let range = book.range("Sheet1").unwrap();
        assert_eq!(range.get(0, 0), Value::Text("Naam"), "the BOM is not part of the first heading");
        assert_eq!(range.get(1, 0), Value::Text("Café"));
        // The same through plain open.
        assert_eq!(Workbook::from_bytes(bytes).unwrap().range("Sheet1").unwrap().get(0, 0), Value::Text("Naam"));
    }
}

#[test]
fn invalid_utf8_falls_back_to_windows_1252() {
    let bytes = b"Naam,Prys\nCaf\xE9,\x805\nSmart \x93quotes\x94,x\n";
    let book = Workbook::from_csv(bytes, &CsvOptions::new()).unwrap();
    let range = book.range("Sheet1").unwrap();
    assert_eq!(range.get(1, 0), Value::Text("Café"));
    assert_eq!(range.get(1, 1), Value::Text("€5"));
    assert_eq!(range.get(2, 0), Value::Text("Smart \u{201C}quotes\u{201D}"));
    // Plain open only takes valid UTF-8 as text, so this one needs from_csv.
    assert!(Workbook::from_bytes(bytes.to_vec()).is_err());
    // Asking for UTF-8 strictly is an error; asking for 1252 is the same as the fallback.
    assert!(matches!(Workbook::from_csv(bytes, &CsvOptions::new().encoding(CsvEncoding::Utf8)), Err(Error::Invalid(_))));
    let forced = Workbook::from_csv(bytes, &CsvOptions::new().encoding(CsvEncoding::Windows1252)).unwrap();
    assert_eq!(forced.range("Sheet1").unwrap().get(1, 0), Value::Text("Café"));
}

fn utf16(text: &str, little: bool, bom: bool) -> Vec<u8> {
    let mut out = Vec::new();
    if bom {
        out.extend(if little { [0xFF, 0xFE] } else { [0xFE, 0xFF] });
    }
    for u in text.encode_utf16() {
        out.extend(if little { u.to_le_bytes() } else { u.to_be_bytes() });
    }
    out
}

#[test]
fn utf16_files() {
    let text = "Naam\tPrys\nCafé 😀\t12.5\n";
    for little in [true, false] {
        let with_bom = utf16(text, little, true);
        // Plain open reads a UTF-16 file that has its byte order mark.
        let book = Workbook::from_bytes(with_bom.clone()).unwrap();
        assert_eq!(book.format(), FileFormat::Csv);
        assert_eq!(book.range("Sheet1").unwrap().get(1, 0), Value::Text("Café 😀"));
        assert_eq!(book.range("Sheet1").unwrap().get(1, 1), Value::Number(12.5));
        let book = Workbook::from_csv(&with_bom, &CsvOptions::new()).unwrap();
        assert_eq!(book.range("Sheet1").unwrap().get(0, 0), Value::Text("Naam"));
        // Without a byte order mark you say which.
        let enc = if little { CsvEncoding::Utf16Le } else { CsvEncoding::Utf16Be };
        let book = Workbook::from_csv(utf16(text, little, false), &CsvOptions::new().encoding(enc)).unwrap();
        assert_eq!(book.range("Sheet1").unwrap().get(1, 0), Value::Text("Café 😀"));
    }
}

// ---- inference ---------------------------------------------------------------------------------

#[test]
fn types_are_inferred() {
    let book = csv(
        "n,v\nint,12\nneg,-3.5\nexp,1.5e3\nfrac,.25\nbool,TRUE\nlow,false\ndate,2026-11-01\ndt,2026-11-01 08:30\ndts,2026-11-01T08:30:15\ntext,hello\n",
    );
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(1, 1), Value::Number(12.0));
    assert_eq!(r.get(2, 1), Value::Number(-3.5));
    assert_eq!(r.get(3, 1), Value::Number(1500.0));
    assert_eq!(r.get(4, 1), Value::Number(0.25));
    assert_eq!(r.get(5, 1), Value::Bool(true));
    assert_eq!(r.get(6, 1), Value::Bool(false));
    assert_eq!(r.get(7, 1), Value::Date(46327.0));
    assert_eq!(r.get(8, 1), Value::Date(46327.0 + 8.5 / 24.0));
    assert!(matches!(r.get(9, 1), Value::Date(n) if (n - (46327.0 + (8.0 * 3600.0 + 30.0 * 60.0 + 15.0) / 86_400.0)).abs() < 1e-9));
    assert_eq!(r.get(10, 1), Value::Text("hello"));
    assert_eq!(r.get(7, 1).to_text(), "2026-11-01");
}

#[test]
fn ids_and_odd_values_stay_text() {
    let book = Workbook::from_csv("v\n007\n-007\n0821234567\n1234567890123456\n+27821234567\n1,234\n12abc\n2026-02-30\n2026-13-01\n1899-12-31\n2026-11-01 25:00\n2026-11-01Z\n0x1F\nNaN\ninf\n1e\n.\n-\n", &CsvOptions::new().delimiter(b';')).unwrap();
    let r = book.range("Sheet1").unwrap();
    for row in 1..r.height() as u32 {
        assert!(matches!(r.get(row, 0), Value::Text(_)), "row {row}: {:?}", r.get(row, 0));
    }
    // 15 digits is still a number, 0 and 0.5 are fine.
    let book = csv("v\n123456789012345\n0\n0.5\n-0.5\n");
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(1, 0), Value::Number(123456789012345.0));
    assert_eq!(r.get(2, 0), Value::Number(0.0));
    assert_eq!(r.get(3, 0), Value::Number(0.5));
    assert_eq!(r.get(4, 0), Value::Number(-0.5));
}

#[test]
fn quoted_fields_are_always_text() {
    let book = csv("a,b,c\n\"12\",\"TRUE\",\"2026-11-01\"\n");
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(1, 0), Value::Text("12"));
    assert_eq!(r.get(1, 1), Value::Text("TRUE"));
    assert_eq!(r.get(1, 2), Value::Text("2026-11-01"));
}

#[test]
fn inference_can_be_switched_off() {
    let book = Workbook::from_csv("a,b,c,d\n12,TRUE,2026-11-01,-1.5\n", &CsvOptions::new().infer_types(false)).unwrap();
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.rows().nth(1).unwrap(), [Value::Text("12"), Value::Text("TRUE"), Value::Text("2026-11-01"), Value::Text("-1.5")]);
}

#[test]
fn decimal_comma() {
    let opts = CsvOptions::new().decimal_comma(true);
    let book = Workbook::from_csv("Item;Price\nPen;12,50\nInk;-3,5e2\nBad;1.234,5\nDot;12.5\n", &opts).unwrap();
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(1, 1), Value::Number(12.5));
    assert_eq!(r.get(2, 1), Value::Number(-350.0));
    assert_eq!(r.get(3, 1), Value::Text("1.234,5"));
    assert_eq!(r.get(4, 1), Value::Text("12.5"));
    // Without it, the comma is not a decimal point.
    let book = Workbook::from_csv("Item;Price\nPen;12,50\n", &CsvOptions::new()).unwrap();
    assert_eq!(book.range("Sheet1").unwrap().get(1, 1), Value::Text("12,50"));
}

// ---- limits ------------------------------------------------------------------------------------

#[test]
fn files_past_excels_size_are_errors() {
    let rows = "a\n".repeat(1_048_577);
    let err = Workbook::from_csv(&rows, &CsvOptions::new()).err().unwrap();
    assert!(matches!(err, Error::Invalid(ref m) if m.contains("rows")), "{err}");
    let cols = "a,".repeat(16_385);
    let err = Workbook::from_csv(&cols, &CsvOptions::new()).err().unwrap();
    assert!(matches!(err, Error::Invalid(ref m) if m.contains("columns")), "{err}");
    // Exactly Excel's size is fine, and trailing empty fields and blank lines do not count.
    let rows = "a\n".repeat(1_048_576) + "\n\n";
    assert_eq!(Workbook::from_csv(&rows, &CsvOptions::new()).unwrap().range("Sheet1").unwrap().height(), 1_048_576);
    let cols = "a,".repeat(16_384) + ",,,\n";
    assert_eq!(Workbook::from_csv(&cols, &CsvOptions::new()).unwrap().range("Sheet1").unwrap().width(), 16_384);
}

#[test]
fn damaged_input_is_never_a_panic() {
    for text in ["\"", "\"\"\"", ",\"", "a,\"b\n", "\u{FEFF}", "\r", "\n\n\n", ",", "\"a\"\"", "a\"b\"c,d"] {
        let _ = Workbook::from_csv(text, &CsvOptions::new());
        let _ = Workbook::from_bytes(text.as_bytes().to_vec());
    }
    for cut in 0..40 {
        let all = "a,\"b\"\"c\",é\r\n1,2,3\r\n".as_bytes();
        let bytes = &all[..cut.min(all.len())];
        let _ = Workbook::from_csv(bytes, &CsvOptions::new());
    }
}

#[cfg(feature = "serde")]
#[test]
fn rows_into_structs() {
    #[derive(serde::Deserialize, PartialEq, Debug)]
    struct Sale {
        item: String,
        qty: u32,
        price: f64,
        paid: bool,
    }
    let book = csv("item,qty,price,paid\nPen,3,12.5,TRUE\nInk,10,99.99,false\n");
    let range = book.range("Sheet1").unwrap();
    let sales: Vec<Sale> = range.deserialize().collect::<Result<_, _>>().unwrap();
    assert_eq!(sales[1], Sale { item: "Ink".into(), qty: 10, price: 99.99, paid: false });
}

// ---- writing -----------------------------------------------------------------------------------

fn xlsx_with(f: impl FnOnce(&mut Writer, excel::write::SheetId)) -> Workbook {
    let mut w = Writer::new();
    let id = w.add_sheet("S").unwrap();
    f(&mut w, id);
    Workbook::from_bytes(w.to_bytes().unwrap()).unwrap()
}

#[test]
fn every_value_kind_is_written() {
    let book = xlsx_with(|w, id| {
        let date = w.add_format(Format::new().num_format("yyyy-mm-dd"));
        let datetime = w.add_format(Format::new().num_format("yyyy-mm-dd hh:mm:ss"));
        let s = w.sheet(id);
        s.write(0, 0, "text", None).unwrap().write(0, 1, 12.5, None).unwrap().write(0, 2, true, None).unwrap();
        s.write(0, 3, CellValue::Date(46327.0), Some(date)).unwrap();
        s.write(0, 4, CellValue::Date(46327.5), Some(datetime)).unwrap();
        s.write(1, 0, CellValue::Error(excel::CellError::NotAvailable), None).unwrap();
        s.write(1, 2, -710.49, None).unwrap();
        s.formula(1, 3, "=C2*2", None, -1420.98).unwrap();
        s.formula(1, 4, "=A1", None, "text").unwrap();
    });
    let csv = book.range("S").unwrap().to_csv(&CsvWriteOptions::new());
    assert_eq!(csv, "text,12.5,TRUE,2026-11-01,2026-11-01 12:00:00\r\n#N/A,,-710.49,-1420.98,text\r\n");
}

#[test]
fn money_never_gets_an_exponent() {
    let book = xlsx_with(|w, id| {
        let s = w.sheet(id);
        for (i, n) in [710.49, 1_000_000.0, 0.1 + 0.2, 1e15, 123_456_789_012.34, 0.000_01, -0.0, 1e21, 1e-12].into_iter().enumerate() {
            s.write(i as u32, 0, n, None).unwrap();
        }
    });
    let out = book.range("S").unwrap().to_csv(&CsvWriteOptions::new().line_ending(LineEnding::Lf));
    assert_eq!(out, "710.49\n1000000\n0.30000000000000004\n1000000000000000\n123456789012.34\n0.00001\n0\n1e21\n1e-12\n");
    // Every number reads back as the very same number.
    let back = csv(&format!("v\n{out}"));
    let r = back.range("Sheet1").unwrap();
    assert_eq!(r.get(3, 0), Value::Number(0.1 + 0.2));
    assert_eq!(r.get(8, 0), Value::Number(1e21));
}

#[test]
fn quoting_styles() {
    let book = csv("a,b,c,d\n\"x,y\",\"say \"\"hi\"\"\",\"two\nlines\",plain\n");
    let range = book.range("Sheet1").unwrap();
    let minimal = "a,b,c,d\r\n\"x,y\",\"say \"\"hi\"\"\",\"two\nlines\",plain\r\n";
    assert_eq!(range.to_csv(&CsvWriteOptions::new()), minimal);
    let text = range.to_csv(&CsvWriteOptions::new().quoting(CsvQuoting::Text));
    assert_eq!(text, "\"a\",\"b\",\"c\",\"d\"\r\n\"x,y\",\"say \"\"hi\"\"\",\"two\nlines\",\"plain\"\r\n");
    let numbers = csv("n,t\n5,x\n");
    let always = numbers.range("Sheet1").unwrap().to_csv(&CsvWriteOptions::new().quoting(CsvQuoting::Always));
    assert_eq!(always, "\"n\",\"t\"\r\n\"5\",\"x\"\r\n");
    let numbers_text = numbers.range("Sheet1").unwrap().to_csv(&CsvWriteOptions::new().quoting(CsvQuoting::Text));
    assert_eq!(numbers_text, "\"n\",\"t\"\r\n5,\"x\"\r\n");
    // Another delimiter and quote.
    let opts = CsvWriteOptions::new().delimiter(b';').quote(b'\'');
    assert_eq!(csv("a\n").range("Sheet1").unwrap().to_csv(&opts), "a\r\n");
    let book = Workbook::from_csv("a;b\nit's;x;y\n", &CsvOptions::new().delimiter(b';')).unwrap();
    assert_eq!(book.range("Sheet1").unwrap().to_csv(&opts), "a;b;\r\n'it''s';x;y\r\n");
}

#[test]
fn text_that_looks_like_another_type_is_quoted_so_it_round_trips() {
    let book = xlsx_with(|w, id| {
        let s = w.sheet(id);
        for (i, t) in ["007", "12", "TRUE", "2026-11-01", "-5", "plain", "12,5"].into_iter().enumerate() {
            s.write(i as u32, 0, t, None).unwrap();
        }
        s.write(7, 0, 12.0, None).unwrap();
    });
    let out = book.range("S").unwrap().to_csv(&CsvWriteOptions::new());
    assert_eq!(out, "007\r\n\"12\"\r\n\"TRUE\"\r\n\"2026-11-01\"\r\n\"-5\"\r\nplain\r\n\"12,5\"\r\n12\r\n");
    let back = csv(&out);
    let r = back.range("Sheet1").unwrap();
    assert_eq!(r.get(1, 0), Value::Text("12"));
    assert_eq!(r.get(2, 0), Value::Text("TRUE"));
    assert_eq!(r.get(3, 0), Value::Text("2026-11-01"));
    assert_eq!(r.get(4, 0), Value::Text("-5"));
    assert_eq!(r.get(6, 0), Value::Text("12,5"));
    assert_eq!(r.get(7, 0), Value::Number(12.0));
}

#[test]
fn line_endings_bom_and_excel_options() {
    let book = csv("a,b\n1,2\n");
    let range = book.range("Sheet1").unwrap();
    assert_eq!(range.to_csv(&CsvWriteOptions::new()), "a,b\r\n1,2\r\n");
    assert_eq!(range.to_csv(&CsvWriteOptions::new().line_ending(LineEnding::Lf)), "a,b\n1,2\n");
    let mut bytes = Vec::new();
    range.write_csv(&mut bytes, &CsvWriteOptions::for_excel()).unwrap();
    assert_eq!(&bytes[..3], [0xEF, 0xBB, 0xBF]);
    assert_eq!(&bytes[3..], b"a,b\r\n1,2\r\n");
    assert!(range.to_csv(&CsvWriteOptions::new().bom(true)).starts_with('\u{FEFF}'));
    assert!(!range.to_csv(&CsvWriteOptions::new()).starts_with('\u{FEFF}'));
    // Reading our own BOM back.
    let again = Workbook::from_csv(&bytes, &CsvOptions::new()).unwrap();
    assert_eq!(again.range("Sheet1").unwrap().get(0, 0), Value::Text("a"));
}

#[test]
fn invalid_write_options() {
    let range_book = csv("a,b\n");
    let range = range_book.range("Sheet1").unwrap();
    let bad = CsvWriteOptions::new().delimiter(b'"');
    assert!(matches!(range.write_csv(Vec::new(), &bad), Err(Error::Invalid(_))));
    assert!(bad.validate().is_err());
    assert!(std::panic::catch_unwind(|| csv("a,b\n").range("Sheet1").unwrap().to_csv(&CsvWriteOptions::new().delimiter(b'\n'))).is_err());
}

#[test]
fn dates_in_other_formats() {
    let book = xlsx_with(|w, id| {
        let d = w.add_format(Format::new().num_format("dd/mm/yyyy"));
        let s = w.sheet(id);
        s.write(0, 0, CellValue::Date(46327.0), Some(d)).unwrap();
        s.write(1, 0, CellValue::Date(46327.0 + 14.5 / 24.0 + 0.25 / 86_400.0), Some(d)).unwrap();
        s.write(2, 0, CellValue::Date(0.5), Some(d)).unwrap();
    });
    let r = book.range("S").unwrap();
    assert_eq!(r.to_csv(&CsvWriteOptions::new()), "2026-11-01\r\n2026-11-01 14:30:00.250\r\n12:00:00\r\n");
    let sa = CsvWriteOptions::new().date_format(DateFormat::custom("%d/%m/%Y %H:%M"));
    assert_eq!(r.to_csv(&sa), "01/11/2026 00:00\r\n01/11/2026 14:30\r\n01/01/1900 12:00\r\n".replace("01/01/1900", "30/12/1899"));
}

#[test]
fn decimal_comma_output() {
    let book = xlsx_with(|w, id| {
        w.sheet(id).write(0, 0, 12.5, None).unwrap().write(0, 1, 3.0, None).unwrap();
    });
    let r = book.range("S").unwrap();
    assert_eq!(r.to_csv(&CsvWriteOptions::new().delimiter(b';').decimal_comma(true)), "12,5;3\r\n");
    // With a comma delimiter such a number must be quoted.
    assert_eq!(r.to_csv(&CsvWriteOptions::new().decimal_comma(true)), "\"12,5\",3\r\n");
}

#[test]
fn formula_injection_guard() {
    let book = xlsx_with(|w, id| {
        let s = w.sheet(id);
        for (i, t) in ["=1+1", "+cmd", "-cmd", "@SUM(A1)", "\tx", "fine", "a=b"].into_iter().enumerate() {
            s.write(i as u32, 0, t, None).unwrap();
        }
        s.write(7, 0, -5.0, None).unwrap();
    });
    let r = book.range("S").unwrap();
    let off = r.to_csv(&CsvWriteOptions::new());
    assert!(off.starts_with("=1+1\r\n+cmd\r\n"), "off by default: {off:?}");
    let on = r.to_csv(&CsvWriteOptions::new().guard_formulas(true));
    assert_eq!(on, "'=1+1\r\n'+cmd\r\n'-cmd\r\n'@SUM(A1)\r\n'\tx\r\nfine\r\na=b\r\n-5\r\n");
}

#[test]
fn every_input_format_can_be_written() {
    // Read from an xlsx, a CSV and an XML Spreadsheet 2003 file, and written as CSV.
    let xml = r#"<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="S"><Table><Row><Cell><Data ss:Type="String">Item</Data></Cell><Cell><Data ss:Type="Number">12.5</Data></Cell></Row></Table></Worksheet></Workbook>"#;
    let book = Workbook::from_bytes(xml.as_bytes().to_vec()).unwrap();
    assert_eq!(book.range("S").unwrap().to_csv(&CsvWriteOptions::new()), "Item,12.5\r\n");
    let book = xlsx_with(|w, id| {
        w.sheet(id).write(0, 0, "Item", None).unwrap().write(0, 1, 12.5, None).unwrap();
    });
    assert_eq!(book.range("S").unwrap().to_csv(&CsvWriteOptions::new()), "Item,12.5\r\n");
    // A partial range starts at its own first cell.
    let part = book.range_in("S", excel::Area::parse("B1:B1").unwrap()).unwrap();
    assert_eq!(part.to_csv(&CsvWriteOptions::new()), "12.5\r\n");
}

#[test]
fn write_workbook_to_bytes_as_csv() {
    let mut w = Writer::new();
    let date = w.add_format(Format::new().num_format("yyyy-mm-dd"));
    let id = w.add_sheet("Only").unwrap();
    let s = w.sheet(id);
    s.write(1, 1, "Item", None).unwrap().write(1, 2, "Price", None).unwrap();
    s.write(2, 1, "Pen, \"blue\"", None).unwrap().write(2, 2, 12.5, None).unwrap();
    s.write(3, 1, CellValue::Date(46327.0), Some(date)).unwrap();
    s.formula(3, 2, "=C3*2", None, 25.0).unwrap();
    s.write(2, 2, 13.5, None).unwrap(); // a later write wins
    let bytes = w.to_bytes_as(FileFormat::Csv).unwrap();
    assert_eq!(String::from_utf8(bytes.clone()).unwrap(), "Item,Price\r\n\"Pen, \"\"blue\"\"\",13.5\r\n2026-11-01,25\r\n");
    // And it reads back.
    let book = Workbook::from_bytes(bytes).unwrap();
    assert_eq!(book.range("Sheet1").unwrap().get(1, 1), Value::Number(13.5));
    assert_eq!(FileFormat::Csv.extension(), "csv");
}

#[test]
fn more_than_one_sheet_needs_a_choice() {
    let mut w = Writer::new();
    let a = w.add_sheet("A").unwrap();
    let b = w.add_sheet("B").unwrap();
    w.sheet(a).write(0, 0, "one", None).unwrap();
    w.sheet(b).write(0, 0, "two", None).unwrap();
    let err = w.to_bytes_as(FileFormat::Csv).err().unwrap();
    assert!(matches!(err, Error::Unsupported(_)));
    assert_eq!(w.sheet_to_csv_bytes(b, &CsvWriteOptions::for_excel()).unwrap(), b"\xEF\xBB\xBFtwo\r\n");
    // The workbook is still good for an xlsx afterwards.
    assert!(w.to_bytes().is_ok());
    // No sheets and empty sheets give an empty file.
    assert_eq!(Writer::new().to_bytes_as(FileFormat::Csv).unwrap(), b"");
    let mut w = Writer::new();
    w.add_sheet("E").unwrap();
    assert_eq!(w.to_bytes_as(FileFormat::Csv).unwrap(), b"");
}

#[test]
fn save_sheet_csv_writes_a_file() {
    let dir = std::env::temp_dir().join(format!("excel-csv-save-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let mut w = Writer::new();
    let id = w.add_sheet("S").unwrap();
    w.sheet(id).write(0, 0, "é", None).unwrap();
    let path = dir.join("out.csv");
    w.save_sheet_csv(id, &path, &CsvWriteOptions::for_excel()).unwrap();
    assert_eq!(std::fs::read(&path).unwrap(), b"\xEF\xBB\xBF\xC3\xA9\r\n");
    w.save_as(dir.join("auto.csv"), FileFormat::Csv).unwrap();
    assert_eq!(std::fs::read(dir.join("auto.csv")).unwrap(), "é\r\n".as_bytes());
    std::fs::remove_dir_all(&dir).unwrap();
}

#[test]
fn csv_round_trips() {
    let source = "id,name,amount,paid,due\r\n007,\"Smith, J\",12.5,TRUE,2026-11-01\r\n0821234567,\"say \"\"hi\"\"\",-3,FALSE,2026-11-02 08:30:00\r\n,,,,\r\n";
    // The trailing all-empty row is a blank row and comes back as one.
    let book = csv(source);
    let out = book.range("Sheet1").unwrap().to_csv(&CsvWriteOptions::new());
    assert_eq!(
        out,
        "id,name,amount,paid,due\r\n007,\"Smith, J\",12.5,TRUE,2026-11-01\r\n0821234567,\"say \"\"hi\"\"\",-3,FALSE,2026-11-02 08:30:00\r\n"
    );
    // Reading what we wrote gives the same cells.
    let again = csv(&out);
    assert_eq!(grid(&book)[..3], grid(&again)[..3]);
    // Tab-separated, UTF-8, through the Excel options.
    let tsv = book.range("Sheet1").unwrap().to_csv(&CsvWriteOptions::for_excel().delimiter(b'\t'));
    let back = Workbook::from_csv(tsv.as_bytes(), &CsvOptions::new()).unwrap();
    assert_eq!(back.range("Sheet1").unwrap().get(1, 1), Value::Text("Smith, J"));
}

// ---- Excel itself ------------------------------------------------------------------------------

/// Reads our output with a real Excel, when asked to: set EXCEL_CSV_CHECK to a folder to write the
/// files into. The check itself is a PowerShell script run by hand; see the CSV chapter of the
/// guide. This only writes the files, so it never starts Excel on its own.
#[test]
fn writes_files_for_the_excel_check() {
    let Some(dir) = std::env::var_os("EXCEL_CSV_CHECK") else { return };
    let dir = std::path::PathBuf::from(dir);
    std::fs::create_dir_all(&dir).unwrap();
    let book = xlsx_with(|w, id| {
        let date = w.add_format(Format::new().num_format("yyyy-mm-dd"));
        let s = w.sheet(id);
        s.write(0, 0, "Naam", None).unwrap().write(0, 1, "Bedrag", None).unwrap().write(0, 2, "Datum", None).unwrap();
        s.write(1, 0, "Café \"Ünï\", Pretoria", None).unwrap().write(1, 1, 12.5, None).unwrap();
        s.write(1, 2, CellValue::Date(46327.0), Some(date)).unwrap();
        s.write(2, 0, "line\nbreak €", None).unwrap().write(2, 1, -710.49, None).unwrap();
    });
    let r = book.range("S").unwrap();
    std::fs::write(dir.join("with_bom.csv"), r.to_csv(&CsvWriteOptions::for_excel())).unwrap();
    std::fs::write(dir.join("no_bom.csv"), r.to_csv(&CsvWriteOptions::new())).unwrap();
}
