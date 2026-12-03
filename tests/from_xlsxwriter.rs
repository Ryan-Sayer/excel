//! Bugs reported against rust_xlsxwriter (jmcnamara/rust_xlsxwriter) that the writer here could also
//! have: files Excel refuses or repairs, and values written wrongly. Made-up data only.

use std::io::Read;

use excel::write::{Chart, ChartKind, DataValidation, Format, Hyperlink, Image, Note, Series, Table, TableColumn, Workbook};
use excel::{Area, Error};

/// Every part of a package by name, as text (parts here are all XML, VML or text; pictures are skipped).
fn parts(bytes: &[u8]) -> Vec<(String, String)> {
    let u16_at = |at: usize| u16::from_le_bytes([bytes[at], bytes[at + 1]]) as usize;
    let u32_at = |at: usize| u32::from_le_bytes([bytes[at], bytes[at + 1], bytes[at + 2], bytes[at + 3]]) as usize;
    let end = (0..=bytes.len() - 22).rev().find(|&i| bytes[i..i + 4] == [0x50, 0x4b, 0x05, 0x06]).expect("end of central directory");
    let (count, mut at) = (u16_at(end + 10), u32_at(end + 16));
    let mut out = Vec::new();
    for _ in 0..count {
        let (method, size, name_len, extra, comment, local) =
            (u16_at(at + 10), u32_at(at + 20), u16_at(at + 28), u16_at(at + 30), u16_at(at + 32), u32_at(at + 42));
        let name = String::from_utf8(bytes[at + 46..at + 46 + name_len].to_vec()).unwrap();
        at += 46 + name_len + extra + comment;
        if name.starts_with("xl/media/") {
            continue;
        }
        let start = local + 30 + u16_at(local + 26) + u16_at(local + 28);
        let raw = &bytes[start..start + size];
        let text = if method == 0 {
            String::from_utf8(raw.to_vec()).unwrap()
        } else {
            let mut s = String::new();
            flate2::read::DeflateDecoder::new(raw).read_to_string(&mut s).unwrap();
            s
        };
        out.push((name, text));
    }
    out
}

fn part<'a>(all: &'a [(String, String)], name: &str) -> &'a str {
    all.iter().find(|(n, _)| n == name).map(|(_, t)| t.as_str()).unwrap_or_else(|| panic!("no part {name}"))
}

/// Panics when any part holds a character XML 1.0 cannot carry.
fn assert_xml_characters_are_legal(all: &[(String, String)]) {
    for (name, text) in all {
        if let Some(c) = text.chars().find(|&c| (c < ' ' && !matches!(c, '\t' | '\n' | '\r')) || c == '\u{FFFE}' || c == '\u{FFFF}') {
            panic!("{name} holds U+{:04X}, which XML cannot carry", c as u32);
        }
    }
}

fn book_with(name: &str) -> (Workbook, excel::write::SheetId) {
    let mut book = Workbook::new();
    let id = book.add_sheet(name).unwrap();
    (book, id)
}

fn invalid(result: excel::Result<Vec<u8>>) -> String {
    match result {
        Err(Error::Invalid(why)) => why,
        Err(other) => panic!("expected Error::Invalid, got {other}"),
        Ok(_) => panic!("expected an error, but the workbook was written"),
    }
}

// rust_xlsxwriter#168: U+FFFE and U+FFFF are not legal in XML and must go out as _xFFFE_ / _xFFFF_.
#[test]
fn fffe_and_ffff_are_escaped_in_text() {
    let (mut book, id) = book_with("Data");
    let s = book.sheet(id);
    s.write(0, 0, "foo-\u{FFFF}12345.txt", None).unwrap();
    s.write(1, 0, "a\u{FFFE}b", None).unwrap();
    s.write_rich(2, 0, &[("rich\u{FFFF}", Some(&Format::new().bold())), ("x", None)], None).unwrap();
    s.note(3, 0, Note::new("note\u{FFFE}").author("me\u{FFFF}")).unwrap();
    s.formula(4, 0, "=1", None, "cached\u{FFFF}").unwrap();
    let bytes = book.to_bytes().unwrap();
    let all = parts(&bytes);
    assert_xml_characters_are_legal(&all);
    assert!(part(&all, "xl/sharedStrings.xml").contains("foo-_xFFFF_12345.txt"));
    assert!(part(&all, "xl/sharedStrings.xml").contains("a_xFFFE_b"));
    // and they read back as the characters that were written
    let read = excel::Workbook::from_bytes(bytes).unwrap();
    let range = read.range("Data").unwrap();
    assert_eq!(range.get(0, 0).as_str(), Some("foo-\u{FFFF}12345.txt"));
}

// rust_xlsxwriter#217: a table column heading with a tab, a carriage return or `_x000D_` text must be
// written in the `_xHHHH_` form Excel compares with the header cell, or Excel repairs the file.
#[test]
fn table_headings_with_control_characters_match_their_cells() {
    let (mut book, id) = book_with("Data");
    let s = book.sheet(id);
    let heads = ["a\tb", "c\rd", "e_x000D_f", "g\nh", "plain"];
    s.add_table(Table::new("Tbl", Area::new(0, 0, 1, 4), heads.iter().map(|h| TableColumn::new(h)).collect())).unwrap();
    let all = parts(&book.to_bytes().unwrap());
    let table = part(&all, "xl/tables/table1.xml");
    assert!(table.contains("name=\"a_x0009_b\""), "{table}");
    assert!(table.contains("name=\"c_x000D_d\""), "{table}");
    assert!(table.contains("name=\"e_x005F_x000D_f\""), "{table}");
    assert!(table.contains("name=\"g_x000a_h\""), "{table}");
    assert!(!table.contains('\t') && !table.contains('\r'));
    assert_xml_characters_are_legal(&all);
}

// rust_xlsxwriter#216: a control character in a string written as an attribute gives XML that is not
// well-formed. Also, a line break in an attribute must be a character reference or it becomes a space.
#[test]
fn control_characters_in_attributes_keep_the_xml_well_formed() {
    let (mut book, id) = book_with("Data");
    book.set_author("au\u{1}thor").set_title("ti\u{2}tle").set_company("co\u{3}mpany");
    let money = book.add_format(Format::new().num_format("0.00\"a\u{1}b\"").font("Fo\u{1}nt"));
    let s = book.sheet(id);
    s.write(0, 0, 1, Some(money)).unwrap();
    s.data_validation(
        DataValidation::whole(Area::new(0, 1, 5, 1), "greaterThan", 1.0)
            .error_message("t\u{1}itle", "line one\nline two\u{2}")
            .input_message("p\u{3}", "tab\there"),
    );
    s.hyperlink(1, 0, Hyperlink::url("https://example.com/").tip("tip\u{1}\nnext"), None).unwrap();
    s.hyperlink(2, 0, Hyperlink::internal("Data!A1").tip("x"), None).unwrap();
    s.insert_image(4, 0, Image::from_bytes(tiny_png()).unwrap().alt_text("alt\u{1}\ntext"));
    s.insert_chart(10, 0, Chart::new(ChartKind::Column).title("T\u{1}").series(Series::new("A1:A2").name("n\u{2}"))).unwrap();
    let all = parts(&book.to_bytes().unwrap());
    assert_xml_characters_are_legal(&all);
    let sheet = part(&all, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains("error=\"line one&#10;line two"), "{sheet}");
    assert!(sheet.contains("prompt=\"tab&#9;here\""), "{sheet}");
    assert!(sheet.contains("tooltip=\"tip_x0001_&#10;next\""), "{sheet}");
}

fn tiny_png() -> Vec<u8> {
    let mut b = b"\x89PNG\r\n\x1a\n".to_vec();
    b.extend_from_slice(&13u32.to_be_bytes());
    b.extend_from_slice(b"IHDR");
    b.extend_from_slice(&4u32.to_be_bytes());
    b.extend_from_slice(&4u32.to_be_bytes());
    b.extend_from_slice(&[8, 2, 0, 0, 0, 0, 0, 0, 0]);
    b.extend_from_slice(&0u32.to_be_bytes());
    b.extend_from_slice(b"IDAT");
    b
}

// rust_xlsxwriter#110: a table that is only its header row makes Excel repair the file.
#[test]
fn header_only_table_is_refused() {
    let (mut book, id) = book_with("Data");
    let err = book.sheet(id).add_table(Table::new("Tbl", Area::new(0, 0, 0, 1), vec![TableColumn::new("a"), TableColumn::new("b")]));
    assert!(matches!(err, Err(Error::Invalid(_))));
}

// rust_xlsxwriter#189: a table name that reads as a cell reference (Q1) or an R1C1 reference makes
// Excel show its recovery prompt.
#[test]
fn table_names_that_read_as_references_are_refused() {
    for name in ["Q1", "XFD1", "R1C1", "RC", "R", "C", "R2", "C12", "RC3", "R1C"] {
        let (mut book, id) = book_with("Data");
        let t = Table::new(name, Area::new(0, 0, 1, 0), vec![TableColumn::new("a")]);
        assert!(book.sheet(id).add_table(t).is_err(), "{name} was accepted");
    }
    let (mut book, id) = book_with("Data");
    for name in ["Sales2", "Rate", "Rc_total", "Ready", "_x", "Car"] {
        let t = Table::new(name, Area::new(0, 0, 1, 0), vec![TableColumn::new("a")]);
        let mut book2 = Workbook::new();
        let id2 = book2.add_sheet("D").unwrap();
        assert!(book2.sheet(id2).add_table(t).is_ok(), "{name} was refused");
    }
    let _ = (&mut book, id);
}

// rust_xlsxwriter#189 (and the table rules Excel enforces): table names are unique across the whole
// workbook, not only on one sheet, and not case sensitive; a heading must not be empty.
#[test]
fn duplicate_table_names_across_sheets_and_empty_headings_are_refused() {
    let mut book = Workbook::new();
    let a = book.add_sheet("A").unwrap();
    let b = book.add_sheet("B").unwrap();
    book.sheet(a).add_table(Table::new("Sales", Area::new(0, 0, 1, 0), vec![TableColumn::new("x")])).unwrap();
    book.sheet(b).add_table(Table::new("SALES", Area::new(0, 0, 1, 0), vec![TableColumn::new("x")])).unwrap();
    assert!(invalid(book.to_bytes()).contains("more than one table"));

    let (mut book, id) = book_with("Data");
    let empty = book.sheet(id).add_table(Table::new("T", Area::new(0, 0, 1, 1), vec![TableColumn::new(""), TableColumn::new("b")]));
    assert!(empty.is_err());
}

// A back-to-front table area used to underflow in Area::width and panic in debug builds.
#[test]
fn back_to_front_table_area_is_an_error_not_a_panic() {
    let (mut book, id) = book_with("Data");
    let t = Table::new("T", Area::new(5, 3, 2, 0), vec![TableColumn::new("a")]);
    assert!(book.sheet(id).add_table(t).is_err());
}

// rust_xlsxwriter#130 / NaN and infinity: a formula's cached result of NaN is written as "NaN", which
// Excel refuses to open.
#[test]
fn non_finite_cached_formula_results_are_refused() {
    let (mut book, id) = book_with("Data");
    let s = book.sheet(id);
    assert!(s.formula(0, 0, "=1/0", None, f64::NAN).is_err());
    assert!(s.formula(0, 0, "=1/0", None, f64::INFINITY).is_err());
    assert!(s.write(0, 0, f64::NEG_INFINITY, None).is_err());
    s.write(1, 0, -0.0, None).unwrap();
    s.write(2, 0, f64::MAX, None).unwrap();
    s.write(3, 0, 5e-324, None).unwrap();
    let all = parts(&book.to_bytes().unwrap());
    let sheet = part(&all, "xl/worksheets/sheet1.xml");
    assert!(!sheet.contains("NaN") && !sheet.contains("inf"), "{sheet}");
}

// rust_xlsxwriter: Excel counts text in UTF-16 units. 16,384 emoji are 32,768 units, one too many,
// and Excel repairs the file; 16,383 fit. The same goes for notes, rich text and sheet names.
#[test]
fn limits_count_utf16_units_not_characters() {
    let (mut book, id) = book_with("Data");
    let s = book.sheet(id);
    assert!(s.write(0, 0, "😀".repeat(16_384).as_str(), None).is_err());
    assert!(s.write(0, 0, "😀".repeat(16_383).as_str(), None).is_ok());
    assert!(s.write(1, 0, "x".repeat(32_767).as_str(), None).is_ok());
    assert!(s.write(1, 0, "x".repeat(32_768).as_str(), None).is_err());
    assert!(s.note(2, 0, Note::new(&"😀".repeat(16_384))).is_err());
    assert!(s.write_rich(3, 0, &[("😀😀", None), (&"😀".repeat(16_383), None)], None).is_err());
    let mut book = Workbook::new();
    assert!(book.add_sheet(&"😀".repeat(16)).is_err());
    assert!(book.add_sheet(&"😀".repeat(15)).is_ok());
    assert!(book.add_sheet("tab\tname").is_err());
}

// rust_xlsxwriter#95 / #44: sheet names with hyphens, spaces, quotes or a cell-like name must be
// quoted in chart ranges.
#[test]
fn chart_ranges_quote_awkward_sheet_names() {
    let mut book = Workbook::new();
    let names = ["Sheet-A", "It's", "Q1", "Plain", "2026 Sales"];
    let ids: Vec<_> = names.iter().map(|n| book.add_sheet(n).unwrap()).collect();
    for (id, name) in ids.iter().zip(names) {
        let _ = name;
        book.sheet(*id).write(0, 0, 1, None).unwrap();
        book.sheet(*id).insert_chart(2, 2, Chart::new(ChartKind::Line).series(Series::new("A1:A3"))).unwrap();
    }
    let all = parts(&book.to_bytes().unwrap());
    let charts: Vec<&str> = all.iter().filter(|(n, _)| n.starts_with("xl/charts/chart")).map(|(_, t)| t.as_str()).collect();
    assert_eq!(charts.len(), 5);
    let joined = charts.join("\n");
    for expected in [
        "<c:f>'Sheet-A'!$A$1:$A$3</c:f>",
        "<c:f>'It''s'!$A$1:$A$3</c:f>",
        "<c:f>'Q1'!$A$1:$A$3</c:f>",
        "<c:f>Plain!$A$1:$A$3</c:f>",
        "<c:f>'2026 Sales'!$A$1:$A$3</c:f>",
    ] {
        assert!(joined.contains(expected), "missing {expected}");
    }
}

// rust_xlsxwriter#94: a name local to the Nth sheet takes localSheetId N-1 (zero-based).
#[test]
fn sheet_local_names_use_zero_based_sheet_ids() {
    let mut book = Workbook::new();
    book.add_sheet("One").unwrap();
    let two = book.add_sheet("Two").unwrap();
    book.define_sheet_name(two, "Local", "Two!$A$1");
    let all = parts(&book.to_bytes().unwrap());
    assert!(part(&all, "xl/workbook.xml").contains("<definedName name=\"Local\" localSheetId=\"1\">Two!$A$1</definedName>"));
}

// Overlapping merged cells, or a merge over a table, make Excel repair the file.
#[test]
fn overlapping_merges_are_refused() {
    let (mut book, id) = book_with("Data");
    book.sheet(id).merge(Area::new(0, 0, 1, 1)).merge(Area::new(1, 1, 2, 2));
    assert!(invalid(book.to_bytes()).contains("overlap"));

    let (mut book, id) = book_with("Data");
    book.sheet(id).merge(Area::new(0, 0, 1, 1)).merge(Area::new(0, 2, 1, 3)).merge(Area::new(2, 0, 3, 3));
    assert!(book.to_bytes().is_ok());

    let (mut book, id) = book_with("Data");
    let s = book.sheet(id);
    s.add_table(Table::new("T", Area::new(5, 0, 8, 1), vec![TableColumn::new("a"), TableColumn::new("b")])).unwrap();
    s.merge(Area::new(7, 1, 7, 3));
    assert!(invalid(book.to_bytes()).contains("table"));
}

// Excel repairs a file whose validation list is over 255 characters or whose message title is over
// 32 characters or message over 255.
#[test]
fn validation_texts_over_excels_limits_are_refused() {
    let items: Vec<String> = (0..60).map(|i| format!("choice{i}")).collect();
    let refs: Vec<&str> = items.iter().map(String::as_str).collect();
    let (mut book, id) = book_with("Data");
    book.sheet(id).data_validation(DataValidation::list_of(Area::new(0, 0, 5, 0), &refs));
    assert!(invalid(book.to_bytes()).contains("255"));

    let (mut book, id) = book_with("Data");
    book.sheet(id).data_validation(DataValidation::whole(Area::new(0, 0, 5, 0), "greaterThan", 1.0).input_message(&"t".repeat(33), "ok"));
    assert!(book.to_bytes().is_err());

    let (mut book, id) = book_with("Data");
    let ok = DataValidation::list_of(Area::new(0, 0, 5, 0), &["Yes", "No"]).error_message(&"t".repeat(32), &"m".repeat(255));
    book.sheet(id).data_validation(ok);
    assert!(book.to_bytes().is_ok());
}

// Setting a width on one column and then a format on a range around it must not spread the width over
// the range; widths Excel cannot store (NaN, past 255, columns past XFD) must not reach the file.
#[test]
fn column_settings_stay_on_their_own_columns() {
    let (mut book, id) = book_with("Data");
    let f = book.add_format(Format::new().bold());
    let s = book.sheet(id);
    s.set_column_width(1, 1, 30.0).set_column_format(0, 3, f);
    s.set_column_width(5, 5, f64::NAN).set_column_width(6, 6, 300.0).set_column_width(10, 20_000, 12.0);
    s.write(0, 0, 1, None).unwrap();
    let all = parts(&book.to_bytes().unwrap());
    let sheet = part(&all, "xl/worksheets/sheet1.xml");
    let cols = &sheet[sheet.find("<cols>").unwrap()..sheet.find("</cols>").unwrap()];
    assert!(cols.contains("<col min=\"1\" max=\"1\" width=\"9.140625\" style=\"1\"/>"), "{cols}");
    assert!(cols.contains("<col min=\"2\" max=\"2\" width=\"30.7109375\" style=\"1\" customWidth=\"1\"/>"), "{cols}");
    assert!(cols.contains("<col min=\"3\" max=\"4\" width=\"9.140625\" style=\"1\"/>"), "{cols}");
    assert!(!cols.contains("NaN") && !cols.contains("min=\"6\""), "{cols}");
    assert!(cols.contains("min=\"7\" max=\"7\" width=\"255.7109375\""), "{cols}");
    assert!(cols.contains("<col min=\"11\" max=\"16384\" width=\"12.7109375\" customWidth=\"1\"/>"), "{cols}");
}

// A height or format on a row that has no cells was dropped; Excel writes such rows as empty <row>s.
#[test]
fn row_height_on_a_row_without_cells_is_kept() {
    let (mut book, id) = book_with("Data");
    let s = book.sheet(id);
    s.write(3, 0, 1, None).unwrap();
    s.write(9, 0, 1, None).unwrap();
    s.set_row_height(1, 40.0).set_row_height(6, 25.0).set_row_height(20, 500.0).set_row_height(3, f64::NAN).hide_row(12);
    let all = parts(&book.to_bytes().unwrap());
    let sheet = part(&all, "xl/worksheets/sheet1.xml");
    let order: Vec<&str> = [
        "<row r=\"2\" ht=\"40\" customHeight=\"1\"/>",
        "<row r=\"4\">",
        "<row r=\"7\" ht=\"25\" customHeight=\"1\"/>",
        "<row r=\"10\">",
        "<row r=\"13\" hidden=\"1\"/>",
        "<row r=\"21\" ht=\"409.5\" customHeight=\"1\"/>",
    ]
    .to_vec();
    let mut at = 0;
    for needle in order {
        at += sheet[at..].find(needle).unwrap_or_else(|| panic!("missing or out of order: {needle} in {sheet}"));
    }
    // a sheet with settings but no cells at all still writes them
    let (mut book, id) = book_with("Empty");
    book.sheet(id).set_row_height(0, 30.0);
    let all = parts(&book.to_bytes().unwrap());
    assert!(part(&all, "xl/worksheets/sheet1.xml").contains("<sheetData><row r=\"1\" ht=\"30\" customHeight=\"1\"/></sheetData>"));
}

// Excel needs at least one visible sheet; a workbook with every sheet hidden is refused.
#[test]
fn a_workbook_with_every_sheet_hidden_is_refused() {
    let (mut book, id) = book_with("Data");
    book.sheet(id).hide();
    assert!(invalid(book.to_bytes()).contains("hidden"));
}

// Excel refuses a formula over 8,192 characters.
#[test]
fn formulas_over_8192_characters_are_refused() {
    let (mut book, id) = book_with("Data");
    let long = format!("=1{}", "+1".repeat(5000));
    assert!(book.sheet(id).formula(0, 0, &long, None, 0.0).is_err());
    assert!(book.sheet(id).dynamic_formula(0, 0, &long, None).is_err());
    let ok = format!("=1{}", "+1".repeat(4000));
    assert!(book.sheet(id).formula(0, 0, &ok, None, 0.0).is_ok());
}

// Newer functions are stored with the prefix and capitals even if typed in lower case.
#[test]
fn newer_functions_typed_in_lower_case_get_the_prefix() {
    let t = excel::formula::to_file("=xlookup(1,A:A,B:B)+encodeurl(\"a b\")+Concat(A1,B1)", None);
    assert_eq!(t.text, "_xlfn.XLOOKUP(1,A:A,B:B)+_xlfn.ENCODEURL(\"a b\")+_xlfn.CONCAT(A1,B1)");
}

// Excel repairs a file whose font name is over 31 characters, whose number format is over 255, or whose
// font size is NaN or zero.
#[test]
fn formats_excel_cannot_store_are_refused_or_brought_in_line() {
    let (mut book, id) = book_with("Data");
    let f = book.add_format(Format::new().font(&"F".repeat(32)));
    book.sheet(id).write(0, 0, 1, Some(f)).unwrap();
    assert!(book.to_bytes().is_err());

    let (mut book, id) = book_with("Data");
    let f = book.add_format(Format::new().num_format(&format!("0\"{}\"", "x".repeat(260))));
    book.sheet(id).write(0, 0, 1, Some(f)).unwrap();
    assert!(book.to_bytes().is_err());

    let (mut book, id) = book_with("Data");
    let nan = book.add_format(Format::new().font_size(f64::NAN));
    let huge = book.add_format(Format::new().font_size(500.0).bold());
    let zero = book.add_format(Format::new().font_size(0.0).italic());
    for (i, f) in [nan, huge, zero].into_iter().enumerate() {
        book.sheet(id).write(i as u32, 0, 1, Some(f)).unwrap();
    }
    let all = parts(&book.to_bytes().unwrap());
    let styles = part(&all, "xl/styles.xml");
    assert!(styles.contains("<sz val=\"409\"/>") && styles.contains("<sz val=\"1\"/>"), "{styles}");
    assert!(!styles.contains("<sz val=\"0\"/>") && !styles.contains("NaN"));
}

// Shape numbers of notes must be unique across the workbook: more than 1,024 notes on a sheet used to
// run into the next sheet's numbers.
#[test]
fn note_shape_numbers_do_not_collide_across_sheets() {
    let mut book = Workbook::new();
    let a = book.add_sheet("A").unwrap();
    let b = book.add_sheet("B").unwrap();
    for r in 0..1100 {
        book.sheet(a).note(r, 0, Note::new("x")).unwrap();
    }
    book.sheet(b).note(0, 0, Note::new("y")).unwrap();
    let all = parts(&book.to_bytes().unwrap());
    let mut ids: Vec<u32> = Vec::new();
    for n in ["xl/drawings/vmlDrawing1.vml", "xl/drawings/vmlDrawing2.vml"] {
        let vml = part(&all, n);
        let idmap = vml.split("o:idmap v:ext=\"edit\" data=\"").nth(1).unwrap().split('"').next().unwrap();
        let blocks: Vec<u32> = idmap.split(',').map(|b| b.parse().unwrap()).collect();
        for shape in vml.split("id=\"_x0000_s").skip(1) {
            let id: u32 = shape.split('"').next().unwrap().parse().unwrap();
            assert!(blocks.contains(&(id / 1024)), "shape {id} is outside the blocks {idmap} of {n}");
            ids.push(id);
        }
    }
    let total = ids.len();
    ids.sort_unstable();
    ids.dedup();
    assert_eq!(ids.len(), total, "two note shapes share a number");
    assert_eq!(total, 1101);
}

// Excel keeps at most 65,530 links on a sheet and repairs a file that has more.
#[test]
fn more_than_65530_links_on_a_sheet_are_refused() {
    let (mut book, id) = book_with("Data");
    let s = book.sheet(id);
    for i in 0..65_530u32 {
        s.hyperlink(i % 1_000_000, (i / 1_000_000) as u16, Hyperlink::url("https://example.com/"), None).unwrap();
    }
    assert!(s.hyperlink(70_000, 0, Hyperlink::url("https://example.com/"), None).is_err());
}

// rust_xlsxwriter#187 / #117: a picture that is cut short, or whose JPEG markers loop, is an error and
// never a panic or a hang.
#[test]
fn damaged_pictures_are_errors() {
    let full = tiny_png();
    for cut in 0..full.len().min(24) {
        let _ = Image::from_bytes(full[..cut].to_vec());
    }
    assert!(Image::from_bytes(vec![0xFF, 0xD8, 0xFF, 0xE0, 0, 0, 0, 0]).is_err());
    assert!(Image::from_bytes(vec![0xFF, 0xD8, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF]).is_err());
    assert!(Image::from_bytes(vec![0xFF, 0xD8, 0xFF, 0xC0, 0, 4]).is_err());
    assert!(Image::from_bytes(b"GIF89a\x01".to_vec()).is_err());
    let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
    png.extend_from_slice(&[0xFF, 0xFF, 0xFF, 0xFF, b'x', b'y', b'z', b'w']);
    let _ = Image::from_bytes(png);
}

// rust_xlsxwriter#107 (saves differ) / writing hands the cells to the file: a second write used to give
// a workbook with empty sheets without a word. It is now an error, and a refused workbook can be fixed
// and written again.
#[test]
fn writing_twice_is_an_error_and_a_refused_workbook_can_be_retried() {
    let (mut book, id) = book_with("Data");
    book.sheet(id).write(0, 0, "x", None).unwrap();
    assert!(book.to_bytes().is_ok());
    assert!(matches!(book.to_bytes(), Err(Error::Unsupported(_))));

    let (mut book, id) = book_with("Data");
    book.sheet(id).write(0, 0, "x", None).unwrap().merge(Area::new(0, 0, 1, 1)).merge(Area::new(1, 1, 2, 2));
    assert!(book.to_bytes().is_err());
    assert!(book.to_bytes().is_err());
}
