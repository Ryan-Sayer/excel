//! Bugs reported against calamine that `excel` could share, each turned into a test on a small
//! made-up file. Every test names the calamine issue it comes from.

use excel::{Area, CellError, SheetKind, Value, Workbook};

// ---------------------------------------------------------------------------------------------
// Building packages by hand
// ---------------------------------------------------------------------------------------------

/// A ZIP with every part stored (not compressed).
fn zip(parts: &[(&str, Vec<u8>)]) -> Vec<u8> {
    let mut out = Vec::new();
    let mut central = Vec::new();
    for (name, data) in parts {
        let offset = out.len() as u32;
        let crc = crc32fast::hash(data);
        out.extend(0x0403_4b50u32.to_le_bytes());
        out.extend([20, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
        out.extend(crc.to_le_bytes());
        out.extend((data.len() as u32).to_le_bytes());
        out.extend((data.len() as u32).to_le_bytes());
        out.extend((name.len() as u16).to_le_bytes());
        out.extend([0, 0]);
        out.extend(name.as_bytes());
        out.extend(data);
        central.extend(0x0201_4b50u32.to_le_bytes());
        central.extend([20, 0, 20, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
        central.extend(crc.to_le_bytes());
        central.extend((data.len() as u32).to_le_bytes());
        central.extend((data.len() as u32).to_le_bytes());
        central.extend((name.len() as u16).to_le_bytes());
        central.extend([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
        central.extend(offset.to_le_bytes());
        central.extend(name.as_bytes());
    }
    let dir_at = out.len() as u32;
    out.extend(&central);
    out.extend(0x0605_4b50u32.to_le_bytes());
    out.extend([0, 0, 0, 0]);
    out.extend((parts.len() as u16).to_le_bytes());
    out.extend((parts.len() as u16).to_le_bytes());
    out.extend((central.len() as u32).to_le_bytes());
    out.extend(dir_at.to_le_bytes());
    out.extend([0, 0]);
    out
}

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

type Parts = Vec<(String, Vec<u8>)>;

fn sheet_xml(rows: &str) -> String {
    format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#)
}

fn rels_xml(items: &[(&str, &str, &str)]) -> String {
    let body: String =
        items.iter().map(|(id, kind, target)| format!(r#"<Relationship Id="{id}" Type="{kind}" Target="{target}"/>"#)).collect();
    format!(r#"<?xml version="1.0"?><Relationships xmlns="{PKG_REL}">{body}</Relationships>"#)
}

/// A one-sheet workbook ("Sheet1") whose rows are `rows`.
fn parts(rows: &str) -> Parts {
    let workbook = format!(
        r#"<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
    );
    let wb_rels = rels_xml(&[
        ("rId1", &format!("{REL}/worksheet"), "worksheets/sheet1.xml"),
        ("rId2", &format!("{REL}/sharedStrings"), "sharedStrings.xml"),
        ("rId3", &format!("{REL}/styles"), "styles.xml"),
    ]);
    let root = rels_xml(&[("rId1", &format!("{REL}/officeDocument"), "xl/workbook.xml")]);
    vec![
        ("_rels/.rels".into(), root.into_bytes()),
        ("xl/workbook.xml".into(), workbook.into_bytes()),
        ("xl/_rels/workbook.xml.rels".into(), wb_rels.into_bytes()),
        ("xl/worksheets/sheet1.xml".into(), sheet_xml(rows).into_bytes()),
    ]
}

fn set(parts: &mut Parts, name: &str, content: impl Into<Vec<u8>>) {
    let content = content.into();
    match parts.iter_mut().find(|(n, _)| n == name) {
        Some(p) => p.1 = content,
        None => parts.push((name.to_string(), content)),
    }
}

fn text_of(parts: &Parts, name: &str) -> String {
    String::from_utf8(parts.iter().find(|(n, _)| n == name).unwrap().1.clone()).unwrap()
}

fn pack(parts: &Parts) -> Vec<u8> {
    let list: Vec<(&str, Vec<u8>)> = parts.iter().map(|(n, d)| (n.as_str(), d.clone())).collect();
    zip(&list)
}

fn open(parts: &Parts) -> Workbook {
    Workbook::from_bytes(pack(parts)).expect("the package opens")
}

fn with_sst(parts: &mut Parts, items: &str) {
    set(parts, "xl/sharedStrings.xml", format!(r#"<?xml version="1.0"?><sst xmlns="{MAIN}">{items}</sst>"#));
}

fn simple(rows: &str) -> Workbook {
    open(&parts(rows))
}

fn a1(book: &Workbook) -> String {
    book.range("Sheet1").unwrap().get(0, 0).to_text()
}

// ---------------------------------------------------------------------------------------------
// Dates and workbook properties
// ---------------------------------------------------------------------------------------------

#[test]
// calamine#706: x15:workbookPr in extLst resets the date1904 flag
fn date1904_survives_the_x15_workbook_pr_extension() {
    let mut p = parts("");
    set(
        &mut p,
        "xl/workbook.xml",
        format!(
            r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><workbookPr date1904="1"/><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><extLst><ext uri="{{140A7094-0E35-4892-8432-C4D2E57EDEB5}}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:workbookPr chartTrackingRefBase="1"/></ext></extLst></workbook>"#
        ),
    );
    assert!(open(&p).is_1904());
}

#[test]
// calamine#722: huge or non-finite serials must convert to something, not panic
fn huge_serials_do_not_panic() {
    for v in [1.8e19, 1.9e19, f64::MAX, f64::INFINITY, f64::NEG_INFINITY, f64::NAN, -1.0e300, 1.0e15] {
        for date1904 in [false, true] {
            let _ = excel::date::from_serial(v, date1904);
        }
        let _ = Value::Date(v).to_text();
    }
}

#[test]
// calamine#602, #251: a time that is 10:00:00 to the display must not read as 09:59:59.999
fn near_whole_seconds_round_to_the_displayed_time() {
    let d = excel::date::from_serial(0.416666666664, false);
    assert_eq!((d.hour, d.minute, d.second), (10, 0, 0.0));
    let d = excel::date::from_serial(0.99998842592, false);
    assert_eq!((d.hour, d.minute, d.second), (23, 59, 59.0));
    // 2021-10-15 19:00:00 as Excel stores it
    let d = excel::date::from_serial(44484.791666666664, false);
    assert_eq!((d.ymd().as_str(), d.hour, d.minute, d.second), ("2021-10-15", 19, 0, 0.0));
}

#[test]
// calamine#215: number formats that only look like dates must stay numbers
fn only_date_formats_make_dates() {
    let codes = [
        (164, "#,##0.00 &quot;days&quot;", false),
        (165, "[Red]0.00;[Blue]-0.00", false),
        (166, "General", false),
        (167, "0.00E+00", false),
        (168, "yyyy-mm-dd hh:mm", true),
        (169, "[$-409]d-mmm-yy;@", true),
        (170, "[h]:mm", true),
        (171, "0.0%", false),
        (172, r"0.0\ \s", false),
        (173, "[$R-436] #,##0.00", false),
        (174, r"[$-F800]dddd\,\ mmmm\ dd\,\ yyyy", true),
    ];
    // Built-ins: 1 (0), 2 (0.00), 9 (0%), 37, 49 (text) are numbers; 14, 22, 45 are dates.
    let builtin = [(1, false), (2, false), (9, false), (37, false), (49, false), (14, true), (22, true), (45, true)];
    let mut fmts = String::new();
    let mut xfs = String::from(r#"<xf numFmtId="0"/>"#);
    let (mut row1, mut row2) = (String::new(), String::new());
    for (i, (id, code, _)) in codes.iter().enumerate() {
        fmts.push_str(&format!(r#"<numFmt numFmtId="{id}" formatCode="{code}"/>"#));
        xfs.push_str(&format!(r#"<xf numFmtId="{id}"/>"#));
        row1.push_str(&format!(r#"<c r="{}1" s="{}"><v>1.5</v></c>"#, (b'A' + i as u8) as char, i + 1));
    }
    for (i, (id, _)) in builtin.iter().enumerate() {
        xfs.push_str(&format!(r#"<xf numFmtId="{id}"/>"#));
        row2.push_str(&format!(r#"<c r="{}2" s="{}"><v>1.5</v></c>"#, (b'A' + i as u8) as char, codes.len() + 1 + i));
    }
    let mut p = parts(&format!(r#"<row r="1">{row1}</row><row r="2">{row2}</row>"#));
    set(
        &mut p,
        "xl/styles.xml",
        format!(
            r#"<styleSheet xmlns="{MAIN}"><numFmts count="{}">{fmts}</numFmts><cellXfs count="30">{xfs}</cellXfs></styleSheet>"#,
            codes.len()
        ),
    );
    let book = open(&p);
    let r = book.range("Sheet1").unwrap();
    for (i, (_, code, date)) in codes.iter().enumerate() {
        assert_eq!(matches!(r.get(0, i as u16), Value::Date(_)), *date, "{code}");
    }
    for (i, (id, date)) in builtin.iter().enumerate() {
        assert_eq!(matches!(r.get(1, i as u16), Value::Date(_)), *date, "built-in {id}");
    }
}

// ---------------------------------------------------------------------------------------------
// Package structure
// ---------------------------------------------------------------------------------------------

#[test]
// calamine#680: a workbook saved as Strict Open XML uses other relationship and namespace URIs
fn strict_open_xml_opens() {
    let strict_rel = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    let strict_main = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    let mut p = parts("");
    set(&mut p, "_rels/.rels", rels_xml(&[("rId1", &format!("{strict_rel}/officeDocument"), "xl/workbook.xml")]));
    set(
        &mut p,
        "xl/workbook.xml",
        format!(
            r#"<workbook xmlns="{strict_main}" xmlns:r="{strict_rel}"><workbookPr date1904="true"/><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
        ),
    );
    set(
        &mut p,
        "xl/_rels/workbook.xml.rels",
        rels_xml(&[
            ("rId1", &format!("{strict_rel}/worksheet"), "worksheets/sheet1.xml"),
            ("rId2", &format!("{strict_rel}/sharedStrings"), "sharedStrings.xml"),
        ]),
    );
    set(
        &mut p,
        "xl/worksheets/sheet1.xml",
        format!(
            r#"<worksheet xmlns="{strict_main}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="d"><v>2026-11-01T12:00:00</v></c><c r="C1" t="b"><v>1</v></c></row></sheetData></worksheet>"#
        ),
    );
    set(&mut p, "xl/sharedStrings.xml", format!(r#"<sst xmlns="{strict_main}"><si><t>Strict</t></si></sst>"#));
    let book = open(&p);
    assert!(book.is_1904());
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Text("Strict"));
    assert!(matches!(r.get(0, 1), Value::Date(_)));
    assert_eq!(r.get(0, 2), Value::Bool(true));
}

#[test]
// calamine#752: the main workbook part need not be called workbook.xml
fn workbook_part_with_another_name() {
    let p: Parts = vec![
        ("_rels/.rels".into(), rels_xml(&[("rId1", &format!("{REL}/officeDocument"), "/xl/book.xml")]).into_bytes()),
        (
            "xl/book.xml".into(),
            format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId9"/></sheets></workbook>"#)
                .into_bytes(),
        ),
        ("xl/_rels/book.xml.rels".into(), rels_xml(&[("rId9", &format!("{REL}/worksheet"), "sheets/one.xml")]).into_bytes()),
        ("xl/sheets/one.xml".into(), sheet_xml(r#"<row r="1"><c r="A1"><v>7</v></c></row>"#).into_bytes()),
    ];
    let book = open(&p);
    assert_eq!(book.range("Data").unwrap().get(0, 0), Value::Number(7.0));
}

#[test]
// calamine#638: minimal package, workbook at the package root
fn workbook_at_the_package_root() {
    let p: Parts = vec![
        ("_rels/.rels".into(), rels_xml(&[("rId1", &format!("{REL}/officeDocument"), "workbook.xml")]).into_bytes()),
        (
            "workbook.xml".into(),
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            )
            .into_bytes(),
        ),
        ("_rels/workbook.xml.rels".into(), rels_xml(&[("rId1", &format!("{REL}/worksheet"), "sheet1.xml")]).into_bytes()),
        (
            "sheet1.xml".into(),
            sheet_xml(r#"<row r="1"><c r="A1" t="inlineStr"><is><t>ARREST BOOKINGS for </t></is></c></row>"#).into_bytes(),
        ),
    ];
    assert_eq!(a1(&open(&p)), "ARREST BOOKINGS for ");
}

#[test]
// calamine#530: ZIP entry names with Windows separators, odd case or a leading slash
fn zip_names_with_backslashes_case_and_leading_slashes() {
    let renamed: Parts = parts(r#"<row r="1"><c r="A1"><v>5</v></c></row>"#)
        .into_iter()
        .map(|(n, d)| {
            let n = match n.as_str() {
                "xl/_rels/workbook.xml.rels" => "xl\\_rels\\workbook.xml.rels".to_string(),
                "xl/workbook.xml" => "XL/Workbook.XML".to_string(),
                "xl/worksheets/sheet1.xml" => "/xl/worksheets/sheet1.xml".to_string(),
                "_rels/.rels" => "./_rels/.rels".to_string(),
                other => other.to_string(),
            };
            (n, d)
        })
        .collect();
    assert_eq!(a1(&open(&renamed)), "5");
}

#[test]
// calamine#530: relationship targets written with backslashes
fn relationship_targets_with_backslashes() {
    let mut p = parts(r#"<row r="1"><c r="A1"><v>5</v></c></row>"#);
    set(&mut p, "xl/_rels/workbook.xml.rels", rels_xml(&[("rId1", &format!("{REL}/worksheet"), "worksheets\\sheet1.xml")]));
    assert_eq!(a1(&open(&p)), "5");
}

#[test]
// calamine#802: an Excel 4 macro sheet must not stop the workbook from opening
fn macro_sheet_is_listed_and_worksheets_still_read() {
    let mut p = parts(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#);
    set(
        &mut p,
        "xl/workbook.xml",
        format!(
            r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Macro1" sheetId="2" r:id="rId5"/></sheets></workbook>"#
        ),
    );
    set(
        &mut p,
        "xl/_rels/workbook.xml.rels",
        rels_xml(&[
            ("rId1", &format!("{REL}/worksheet"), "worksheets/sheet1.xml"),
            ("rId5", "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet", "macrosheets/sheet1.xml"),
        ]),
    );
    set(&mut p, "xl/macrosheets/sheet1.xml", "<xm:macrosheet xmlns:xm=\"urn:x\"/>");
    let book = open(&p);
    assert_eq!(book.sheets()[1].kind, SheetKind::Macro);
    assert_eq!(book.range("Sheet1").unwrap().get(0, 0), Value::Number(1.0));
    assert!(book.range("Macro1").is_err());
}

#[test]
// calamine#235, #634: every element in a non-default namespace prefix, defined names included
fn prefixed_namespaces_everywhere() {
    let mut p = parts("");
    set(
        &mut p,
        "xl/workbook.xml",
        format!(
            r#"<x:workbook xmlns:x="{MAIN}" xmlns:r="{REL}"><x:workbookPr date1904="1"/><x:sheets><x:sheet name="Sheet1" sheetId="1" r:id="rId1"/></x:sheets><x:definedNames><x:definedName name="Rate" localSheetId="0">Sheet1!$B$1</x:definedName><x:definedName name="Hid" hidden="1">Sheet1!$A$1</x:definedName></x:definedNames></x:workbook>"#
        ),
    );
    set(
        &mut p,
        "xl/worksheets/sheet1.xml",
        format!(
            r#"<x:worksheet xmlns:x="{MAIN}"><x:dimension ref="A1:B1"/><x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>a</x:t></x:is></x:c><x:c r="B1" x:s="0"><x:f>1+1</x:f><x:v>2</x:v></x:c></x:row></x:sheetData><x:mergeCells count="1"><x:mergeCell ref="C1:D1"/></x:mergeCells></x:worksheet>"#
        ),
    );
    let book = open(&p);
    assert!(book.is_1904());
    let names = book.defined_names();
    assert_eq!(names.len(), 2);
    assert_eq!((names[0].name.as_str(), names[0].formula.as_str(), names[0].sheet), ("Rate", "Sheet1!$B$1", Some(0)));
    assert!(names[1].hidden);
    let r = book.range_with_formulas("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Text("a"));
    assert_eq!(r.get(0, 1), Value::Number(2.0));
    assert_eq!(r.formula(0, 1), Some("1+1"));
    assert_eq!(book.merged_cells("Sheet1").unwrap(), [Area::parse("C1:D1").unwrap()]);
}

#[test]
// calamine#821: XML parts saved as UTF-16 with a byte order mark
fn utf16_parts_are_read() {
    fn utf16(xml: &str, big_endian: bool) -> Vec<u8> {
        let mut out = if big_endian { vec![0xFE, 0xFF] } else { vec![0xFF, 0xFE] };
        for u in xml.encode_utf16() {
            out.extend(if big_endian { u.to_be_bytes() } else { u.to_le_bytes() });
        }
        out
    }
    let mut p = parts(r#"<row r="1"><c r="A1" t="s"><v>0</v></c></row>"#);
    with_sst(&mut p, "<si><t>Café</t></si>");
    for (name, big) in [("_rels/.rels", false), ("xl/workbook.xml", true), ("xl/_rels/workbook.xml.rels", false)] {
        let xml = text_of(&p, name);
        set(&mut p, name, utf16(&xml, big));
    }
    let xml = text_of(&p, "xl/sharedStrings.xml").replace("<?xml version=\"1.0\"?>", "<?xml version=\"1.0\" encoding=\"UTF-16\"?>");
    set(&mut p, "xl/sharedStrings.xml", utf16(&xml, false));
    assert_eq!(a1(&open(&p)), "Café");
}

// ---------------------------------------------------------------------------------------------
// Cell contents
// ---------------------------------------------------------------------------------------------

#[test]
// calamine#648: inline strings written as CDATA
fn inline_string_in_cdata() {
    let book = simple(r#"<row r="1"><c r="A1" t="inlineStr"><is><t><![CDATA[a < b & c]]></t></is></c></row>"#);
    assert_eq!(a1(&book), "a < b & c");
}

#[test]
// calamine#633: t="inlineStr" with the text in a <v> instead of <is>
fn inline_string_with_a_v_element() {
    let book = simple(r#"<row r="1"><c r="A1" t="inlineStr"><v>1.</v></c><c r="B1" t="inlineStr"><v>a &amp; b</v></c></row>"#);
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Text("1."));
    assert_eq!(r.get(0, 1), Value::Text("a & b"));
}

#[test]
// calamine's cells reader: a formula's text result held in CDATA inside <v>
fn formula_string_result_in_cdata() {
    let book = simple(r#"<row r="1"><c r="A1" t="str"><f>"x"</f><v><![CDATA[a < b]]></v></c></row>"#);
    assert_eq!(a1(&book), "a < b");
}

#[test]
// calamine#636: rich text runs after a plain <t> all belong to the string
fn rich_text_runs_after_a_plain_t() {
    let mut p = parts(r#"<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>"#);
    with_sst(
        &mut p,
        r#"<si><t>tval</t><r><t>rval1</t></r><r><rPr><b/></rPr><t>rval2</t></r></si><si><r><t>a</t></r><rPh sb="0" eb="1"><t>ignored</t></rPh><phoneticPr fontId="1"/></si>"#,
    );
    let book = open(&p);
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Text("tvalrval1rval2"));
    assert_eq!(r.get(0, 1), Value::Text("a"));
}

#[test]
// calamine#607: t="s" with an empty <v/> is an empty cell, not the first shared string
fn shared_string_cell_with_empty_v_is_empty() {
    let mut p = parts(
        r#"<row r="1"><c r="A1" t="s"><v/></c><c r="B1" t="s"><v></v></c><c r="C1" t="s"/><c r="D1" t="s"><v>0</v></c><c r="E1" t="s"><v>99</v></c></row>"#,
    );
    with_sst(&mut p, "<si><t>first</t></si>");
    let book = open(&p);
    let r = book.range("Sheet1").unwrap();
    for c in [0, 1, 2, 4] {
        assert_eq!(r.get(0, c), Value::Empty, "column {c}");
    }
    assert_eq!(r.get(0, 3), Value::Text("first"));
}

#[test]
// calamine#420: empty s="" attributes
fn empty_style_attribute() {
    let book = simple(r#"<row r="1"><c r="A1" s="" t="n"><v>3</v></c><c r="B1" s=""><v>4</v></c></row>"#);
    let r = book.range("Sheet1").unwrap();
    assert_eq!((r.get(0, 0), r.get(0, 1)), (Value::Number(3.0), Value::Number(4.0)));
}

#[test]
// calamine#261: rows and cells without an r attribute are placed in the order they appear
fn rows_and_cells_without_r() {
    let book = simple(
        r#"<row><c><v>1</v></c><c><v>2</v></c><c r="D1"><v>3</v></c><c><v>4</v></c></row><row r="5"><c t="inlineStr"><is><t>x</t></is></c></row><row><c><v>6</v></c></row>"#,
    );
    let r = book.range("Sheet1").unwrap();
    assert_eq!(
        (r.get(0, 0), r.get(0, 1), r.get(0, 3), r.get(0, 4)),
        (Value::Number(1.0), Value::Number(2.0), Value::Number(3.0), Value::Number(4.0))
    );
    assert_eq!(r.get(4, 0), Value::Text("x"));
    assert_eq!(r.get(5, 0), Value::Number(6.0));
}

#[test]
// calamine#754: newer Excel error values read as themselves; the rest as #VALUE!, never a failed sheet
fn newer_error_values() {
    let book = simple(
        r##"<row r="1"><c r="A1" t="e"><v>#SPILL!</v></c><c r="B1" t="e"><v>#CALC!</v></c><c r="C1" t="e"><v>#GETTING_DATA</v></c><c r="D1" t="e"><v>#FIELD!</v></c><c r="E1" t="e"><v>#WHAT!</v></c><c r="F1" t="e"><v>#N/A</v></c><c r="G1" t="e"><v>#PYTHON!</v></c></row>"##,
    );
    let r = book.range("Sheet1").unwrap();
    let got: Vec<Value> = (0..7).map(|c| r.get(0, c)).collect();
    assert_eq!(
        got,
        [
            Value::Error(CellError::Spill),
            Value::Error(CellError::Calc),
            Value::Error(CellError::GettingData),
            Value::Error(CellError::Field),
            Value::Error(CellError::Value),
            Value::Error(CellError::NotAvailable),
            Value::Error(CellError::Python)
        ]
    );
}

#[test]
// calamine#724: only 1/0/true/false are booleans; anything else must not turn into TRUE
fn unrecognised_boolean_text_is_not_true() {
    let book = simple(
        r#"<row r="1"><c r="A1" t="b"><v>1</v></c><c r="B1" t="b"><v>0</v></c><c r="C1" t="b"><v>TRUE</v></c><c r="D1" t="b"><v>nonsense</v></c><c r="E1" t="b"><v>false</v></c></row>"#,
    );
    let r = book.range("Sheet1").unwrap();
    let got: Vec<Value> = (0..5).map(|c| r.get(0, c)).collect();
    assert_eq!(got, [Value::Bool(true), Value::Bool(false), Value::Bool(true), Value::Bool(false), Value::Bool(false)]);
}

#[test]
// calamine#489, #469, #465: _x000D_ is a carriage return; _x005F_x000D_ is the literal text
fn office_escapes_in_every_kind_of_string() {
    let mut p = parts(
        r#"<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr"><is><t>b_x000D__x000A_c</t></is></c><c r="C1" t="str"><v>x_x000D_y</v></c><c r="D1" t="s"><v>1</v></c></row>"#,
    );
    with_sst(&mut p, "<si><t>a_x000D_\nb</t></si><si><t>_x005F_x000D_ and _x000d_</t></si>");
    let book = open(&p);
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Text("a\r\nb"));
    assert_eq!(r.get(0, 1), Value::Text("b\r\nc"));
    assert_eq!(r.get(0, 2), Value::Text("x\ry"));
    assert_eq!(r.get(0, 3), Value::Text("_x000D_ and \r"));
}

// ---------------------------------------------------------------------------------------------
// Sizes, references and damaged files
// ---------------------------------------------------------------------------------------------

#[test]
// calamine#693: two legal cells far apart must not make a grid of 17 billion cells
fn sparse_sheet_is_an_error_not_an_abort() {
    let book = simple(r#"<row r="1"><c r="A1"><v>1</v></c></row><row r="1048576"><c r="XFD1048576"><v>2</v></c></row>"#);
    assert!(book.range("Sheet1").is_err());
    assert!(book.range_in("Sheet1", Area::parse("A1:XFD1048576").unwrap()).is_err());
    // Streaming has no such limit, and a small area is fine.
    let mut rows = book.rows("Sheet1").unwrap();
    let mut seen = Vec::new();
    while let Some(row) = rows.next_row().unwrap() {
        seen.push(row.index);
    }
    assert_eq!(seen, [0, 1_048_575]);
    let part = book.range_in("Sheet1", Area::parse("A1:B2").unwrap()).unwrap();
    assert_eq!(part.get(0, 0), Value::Number(1.0));
}

#[test]
// calamine#692: a dimension written back to front
fn reversed_dimension() {
    let mut p = parts("");
    set(
        &mut p,
        "xl/worksheets/sheet1.xml",
        format!(
            r#"<worksheet xmlns="{MAIN}"><dimension ref="C3:A1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
        ),
    );
    let book = open(&p);
    let mut rows = book.rows("Sheet1").unwrap();
    assert!(rows.next_row().unwrap().is_some());
    assert_eq!(rows.dimension(), Some(Area::parse("A1:C3").unwrap()));
    assert_eq!(book.range("Sheet1").unwrap().get(0, 0), Value::Number(1.0));
}

#[test]
// Not from calamine: the declared dimension is only a hint. A small sheet is read straight into a grid
// over it, so one that is too small, too big, or missing must still give the cells actually there.
fn wrong_dimension_is_only_a_hint() {
    let sheet = |dim: &str| {
        let mut p = parts("");
        set(
            &mut p,
            "xl/worksheets/sheet1.xml",
            format!(
                r#"<worksheet xmlns="{MAIN}">{dim}<sheetData><row r="2"><c r="B2"><v>1</v></c><c r="C2" t="inlineStr"><is><t>x</t></is></c></row><row r="5"><c r="E5" t="b"><v>1</v></c></row></sheetData></worksheet>"#
            ),
        );
        open(&p)
    };
    for dim in [r#"<dimension ref="B2:C2"/>"#, r#"<dimension ref="A1:Z99"/>"#, r#"<dimension ref="B2:E5"/>"#, ""] {
        let book = sheet(dim);
        let range = book.range("Sheet1").unwrap();
        assert_eq!(range.area(), Some(Area::parse("B2:E5").unwrap()), "{dim}");
        assert_eq!(range.get(1, 1), Value::Number(1.0), "{dim}");
        assert_eq!(range.get(1, 2), Value::Text("x"), "{dim}");
        assert_eq!(range.get(4, 4), Value::Bool(true), "{dim}");
        assert_eq!(range.get(0, 0), Value::Empty, "{dim}");
        let part = book.range_in("Sheet1", Area::parse("C1:E3").unwrap()).unwrap();
        assert_eq!(part.area(), Some(Area::parse("C1:E3").unwrap()), "{dim}");
        assert_eq!(part.get(1, 2), Value::Text("x"), "{dim}");
        assert_eq!(part.get(1, 1), Value::Empty, "{dim}");
        assert_eq!(part.get(4, 4), Value::Empty, "{dim}");
    }
}

#[test]
// calamine#709, #694: crafted cell and row references must not overflow
fn crafted_references_do_not_overflow() {
    let book = simple(
        r#"<row r="1"><c r="ZZZZZZZZZZZZ1"><v>1</v></c><c r="A99999999999999999999"><v>2</v></c><c r="XFE1"><v>3</v></c><c r="B1"><v>4</v></c></row><row r="4294967295"><c><v>5</v></c></row><row><c><v>6</v></c></row><row><c><v>7</v></c></row>"#,
    );
    let mut rows = book.rows("Sheet1").unwrap();
    while let Some(row) = rows.next_row().unwrap() {
        let _ = row.cells().count();
    }
    let _ = book.range("Sheet1");
}

#[test]
// calamine#284: a shared string table cut off mid-way keeps what was read
fn truncated_shared_strings_do_not_fail_the_workbook() {
    let mut p = parts(r#"<row r="1"><c r="A1" t="s"><v>0</v></c></row>"#);
    set(&mut p, "xl/sharedStrings.xml", format!(r#"<sst xmlns="{MAIN}"><si><t>kept</t></si><si><t>cut o"#));
    assert_eq!(a1(&open(&p)), "kept");
}

#[test]
// calamine#587: table relationship with an absolute target; #589: a table with no data rows
fn tables_with_absolute_targets_and_no_rows() {
    let mut p =
        parts(r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c><c r="B1" t="inlineStr"><is><t>Qty</t></is></c></row>"#);
    set(&mut p, "xl/worksheets/_rels/sheet1.xml.rels", rels_xml(&[("rId1", &format!("{REL}/table"), "/xl/tables/table1.xml")]));
    set(
        &mut p,
        "xl/tables/table1.xml",
        format!(
            r#"<table xmlns="{MAIN}" id="1" name="Empty" displayName="Empty" ref="A1:B1"><tableColumns count="2"><tableColumn id="1" name="Name"/><tableColumn id="2" name="Qty"/></tableColumns></table>"#
        ),
    );
    let book = open(&p);
    let table = book.table("empty").unwrap();
    assert_eq!(table.data_area(), None);
    let (_, range) = book.table_range("Empty").unwrap();
    assert_eq!((range.height(), range.width()), (1, 2));
    assert_eq!(range.get(0, 0), Value::Text("Name"));
}

// ---------------------------------------------------------------------------------------------
// Shared formulas
// ---------------------------------------------------------------------------------------------

fn formulas_of(rows: &str) -> (Workbook, &'static str) {
    (simple(rows), "Sheet1")
}

#[test]
// calamine#644, #663: names and functions that look like cell references stay as written
fn shared_formula_keeps_function_and_name_lookalikes() {
    let (book, name) = formulas_of(
        r#"<row r="1"><c r="B1"><f t="shared" ref="B1:B3" si="0">LOG10(ABS(A1)+1)+NO1_VARIABLE+ATAN2(A1,1)</f><v>1</v></c></row><row r="2"><c r="B2"><f t="shared" si="0"/><v>1</v></c></row><row r="3"><c r="B3"><f t="shared" si="0"/><v>1</v></c></row>"#,
    );
    let r = book.range_with_formulas(name).unwrap();
    assert_eq!(r.formula(2, 1), Some("LOG10(ABS(A3)+1)+NO1_VARIABLE+ATAN2(A3,1)"));
}

#[test]
// calamine#565, #567, #579: shared across both axes, with absolute parts and whole row/column ranges
fn shared_formula_across_two_axes_with_absolutes_and_whole_ranges() {
    let (book, name) = formulas_of(
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:C3" si="0">$F1+F$1+SUM(G:H)+SUM(2:3)</f><v>0</v></c><c r="B1"><f t="shared" si="0"/><v>0</v></c><c r="C1"><f t="shared" si="0"/><v>0</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>0</v></c><c r="B2"><f t="shared" si="0"/><v>0</v></c></row><row r="3"><c r="C3"><f t="shared" si="0"/><v>0</v></c></row>"#,
    );
    let r = book.range_with_formulas(name).unwrap();
    assert_eq!(r.formula(0, 0), Some("$F1+F$1+SUM(G:H)+SUM(2:3)"));
    assert_eq!(r.formula(0, 2), Some("$F1+H$1+SUM(I:J)+SUM(2:3)"));
    assert_eq!(r.formula(1, 1), Some("$F2+G$1+SUM(H:I)+SUM(3:4)"));
    assert_eq!(r.formula(2, 2), Some("$F3+H$1+SUM(I:J)+SUM(4:5)"));
}

#[test]
// calamine#553: non-Latin text in a shared formula
fn shared_formula_with_unicode_text() {
    let (book, name) = formulas_of(
        r#"<row r="1"><c r="B1" t="str"><f t="shared" ref="B1:B2" si="0">IF(A1="한국어 &amp; Ünï",A1,"é")</f><v>x</v></c></row><row r="2"><c r="B2" t="str"><f t="shared" si="0"/><v>y</v></c></row>"#,
    );
    let r = book.range_with_formulas(name).unwrap();
    assert_eq!(r.formula(1, 1), Some("IF(A2=\"한국어 & Ünï\",A2,\"é\")"));
}

#[test]
// calamine#266: formulas with text results (t="str") on every row of a shared formula
fn shared_string_formulas_keep_text_and_formula() {
    let (book, name) = formulas_of(
        r#"<row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c></row><row r="2"><c r="A2" t="str"><f t="shared" ref="A2:A4" si="0">CONCATENATE(A1,"a")</f><v>aa</v></c></row><row r="3"><c r="A3" t="str"><f t="shared" si="0"/><v>aaa</v></c></row><row r="4"><c r="A4" t="str"><f t="shared" si="0"/><v>aaaa</v></c></row>"#,
    );
    let r = book.range_with_formulas(name).unwrap();
    assert_eq!(r.get(3, 0), Value::Text("aaaa"));
    assert_eq!(r.formula(3, 0), Some("CONCATENATE(A3,\"a\")"));
}

// ---------------------------------------------------------------------------------------------
// Excel 97-2003
// ---------------------------------------------------------------------------------------------

fn rec(kind: u16, body: &[u8]) -> Vec<u8> {
    let mut out = kind.to_le_bytes().to_vec();
    out.extend((body.len() as u16).to_le_bytes());
    out.extend(body);
    out
}

fn cell(row: u16, col: u16, xf: u16) -> Vec<u8> {
    [row.to_le_bytes(), col.to_le_bytes(), xf.to_le_bytes()].concat()
}

/// An `XLUnicodeString` in one-byte characters.
fn ustr(s: &str) -> Vec<u8> {
    let mut out = (s.len() as u16).to_le_bytes().to_vec();
    out.push(0);
    out.extend(s.bytes());
    out
}

fn bof(kind: u16) -> Vec<u8> {
    rec(0x0809, &[0x0600u16.to_le_bytes(), kind.to_le_bytes(), [0, 0], [0, 0], [0, 0], [0, 0], [0, 0], [0, 0]].concat())
}

/// One worksheet "Sheet1" with the given shared strings, custom formats, cell style number formats
/// (the first is style 0) and sheet records.
fn xls_stream(strings: &[&str], formats: &[(u16, &str)], xf_formats: &[u16], sheet: &[u8]) -> Vec<u8> {
    let mut sst = Vec::new();
    sst.extend((strings.len() as u32).to_le_bytes());
    sst.extend((strings.len() as u32).to_le_bytes());
    for s in strings {
        sst.extend(ustr(s));
    }
    let mut globals = bof(0x0005);
    for (id, code) in formats {
        globals.extend(rec(0x041E, &[id.to_le_bytes().to_vec(), ustr(code)].concat()));
    }
    for ifmt in xf_formats {
        let mut xf = vec![0u8; 20];
        xf[2..4].copy_from_slice(&ifmt.to_le_bytes());
        globals.extend(rec(0x00E0, &xf));
    }
    let bound_at = globals.len();
    let mut b = 0u32.to_le_bytes().to_vec();
    b.extend([0, 0, 6, 0]);
    b.extend(b"Sheet1");
    globals.extend(rec(0x0085, &b));
    globals.extend(rec(0x00FC, &sst));
    globals.extend(rec(0x000A, &[]));
    let at = globals.len() as u32;
    globals[bound_at + 4..bound_at + 8].copy_from_slice(&at.to_le_bytes());
    globals.extend(bof(0x0010));
    globals.extend(sheet);
    globals.extend(rec(0x000A, &[]));
    globals
}

/// Wraps one stream called `Workbook` in a compound file with 512-byte sectors.
fn compound(stream: &[u8]) -> Vec<u8> {
    const END: u32 = 0xFFFF_FFFE;
    const FREE: u32 = 0xFFFF_FFFF;
    let mini = stream.len() < 4096;
    let mut sectors: Vec<Vec<u8>> = Vec::new();
    let mut fat: Vec<u32> = Vec::new();
    let chain = |sectors: &mut Vec<Vec<u8>>, fat: &mut Vec<u32>, data: &[u8], size: usize| -> u32 {
        let first = sectors.len() as u32;
        let n = data.len().div_ceil(size).max(1);
        for i in 0..n {
            let mut s = data[i * size..((i + 1) * size).min(data.len())].to_vec();
            s.resize(512, 0);
            sectors.push(s);
            fat.push(if i + 1 == n { END } else { first + i as u32 + 1 });
        }
        first
    };
    let (start, mini_fat_start, mini_fat_count, root_start, root_size) = if mini {
        // The stream lives in the mini stream (64-byte sectors) held by the root entry.
        let mut mini_stream = stream.to_vec();
        let n = stream.len().div_ceil(64);
        mini_stream.resize(n * 64, 0);
        let mini_fat: Vec<u8> = (0..n).flat_map(|i| if i + 1 == n { END } else { i as u32 + 1 }.to_le_bytes()).collect();
        let root = chain(&mut sectors, &mut fat, &mini_stream, 512);
        let mf = chain(&mut sectors, &mut fat, &mini_fat, 512);
        (0u32, mf, 1u32, root, mini_stream.len() as u64)
    } else {
        (chain(&mut sectors, &mut fat, stream, 512), END, 0, END, 0)
    };
    let mut directory = vec![0u8; 512];
    let mut entry = |at: usize, name: &str, kind: u8, child: u32, start: u32, size: u64| {
        let units: Vec<u16> = name.encode_utf16().chain([0]).collect();
        for (i, u) in units.iter().enumerate() {
            directory[at + i * 2..at + i * 2 + 2].copy_from_slice(&u.to_le_bytes());
        }
        directory[at + 64..at + 66].copy_from_slice(&((units.len() * 2) as u16).to_le_bytes());
        directory[at + 66] = kind;
        directory[at + 68..at + 72].copy_from_slice(&FREE.to_le_bytes());
        directory[at + 72..at + 76].copy_from_slice(&FREE.to_le_bytes());
        directory[at + 76..at + 80].copy_from_slice(&child.to_le_bytes());
        directory[at + 116..at + 120].copy_from_slice(&start.to_le_bytes());
        directory[at + 120..at + 128].copy_from_slice(&size.to_le_bytes());
    };
    entry(0, "Root Entry", 5, 1, root_start, root_size);
    entry(128, "Workbook", 2, FREE, start, stream.len() as u64);
    let dir = chain(&mut sectors, &mut fat, &directory, 512);
    let fat_sector = sectors.len() as u32;
    fat.push(0xFFFF_FFFD);
    let mut fat_bytes: Vec<u8> = fat.iter().flat_map(|v| v.to_le_bytes()).collect();
    fat_bytes.resize(512, 0xFF);
    sectors.push(fat_bytes);

    let mut header = vec![0u8; 512];
    header[..8].copy_from_slice(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    header[24..26].copy_from_slice(&0x3Eu16.to_le_bytes());
    header[26..28].copy_from_slice(&3u16.to_le_bytes());
    header[28..30].copy_from_slice(&0xFFFEu16.to_le_bytes());
    header[30..32].copy_from_slice(&9u16.to_le_bytes());
    header[32..34].copy_from_slice(&6u16.to_le_bytes());
    header[44..48].copy_from_slice(&1u32.to_le_bytes());
    header[48..52].copy_from_slice(&dir.to_le_bytes());
    header[56..60].copy_from_slice(&4096u32.to_le_bytes());
    header[60..64].copy_from_slice(&mini_fat_start.to_le_bytes());
    header[64..68].copy_from_slice(&mini_fat_count.to_le_bytes());
    header[68..72].copy_from_slice(&END.to_le_bytes());
    for i in 0..109 {
        let v = if i == 0 { fat_sector } else { FREE };
        header[76 + i * 4..80 + i * 4].copy_from_slice(&v.to_le_bytes());
    }
    let mut file = header;
    for s in sectors {
        file.extend(s);
    }
    file
}

fn xls(strings: &[&str], formats: &[(u16, &str)], xf_formats: &[u16], sheet: &[u8]) -> Workbook {
    Workbook::from_bytes(compound(&xls_stream(strings, formats, xf_formats, sheet))).expect("opens")
}

#[test]
// calamine#678: an empty string in an .xls is text, not a blank cell
fn xls_empty_strings_are_text() {
    let mut s = rec(0x00FD, &[cell(0, 0, 0), 0u32.to_le_bytes().to_vec()].concat());
    s.extend(rec(0x0204, &[cell(0, 1, 0), ustr("")].concat()));
    s.extend(rec(0x0201, &cell(0, 2, 0)));
    let book = xls(&[""], &[], &[0], &s);
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Text(""));
    assert_eq!(r.get(0, 1), Value::Text(""));
    assert_eq!(r.get(0, 2), Value::Empty);
}

#[test]
// calamine#655: RSTRING cells (a label with formatting runs)
fn xls_rstring_cells() {
    let mut body = [cell(0, 0, 0), ustr("Rich text")].concat();
    body.extend(2u16.to_le_bytes());
    body.extend([0, 0, 0, 0, 4, 0, 1, 0]);
    let s = rec(0x00D6, &body);
    let book = xls(&[], &[], &[0], &s);
    assert_eq!(book.range("Sheet1").unwrap().get(0, 0), Value::Text("Rich text"));
}

#[test]
// calamine#640: a formula's numeric result in a date-formatted cell is a date
fn xls_formula_results_use_the_cell_format() {
    let mut s = rec(0x0006, &[cell(0, 0, 1), 45_000.0f64.to_le_bytes().to_vec(), vec![0; 6]].concat());
    s.extend(rec(0x0006, &[cell(0, 1, 0), 45_000.0f64.to_le_bytes().to_vec(), vec![0; 6]].concat()));
    let book = xls(&[], &[], &[0, 14], &s);
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Date(45_000.0));
    assert_eq!(r.get(0, 1), Value::Number(45_000.0));
}

#[test]
// calamine#798: custom formats may reuse the ids 50-58 that are built-in East Asian dates
fn xls_format_records_with_low_ids_win_over_built_ins() {
    let s = [
        rec(0x0203, &[cell(0, 0, 1), 1.5f64.to_le_bytes().to_vec()].concat()),
        rec(0x0203, &[cell(0, 1, 2), 1.5f64.to_le_bytes().to_vec()].concat()),
    ]
    .concat();
    let book = xls(&[], &[(50, "0.00"), (51, "yyyy-mm-dd")], &[0, 50, 51], &s);
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Number(1.5));
    assert_eq!(r.get(0, 1), Value::Date(1.5));
}

#[test]
// calamine#700: cached chart data inside a sheet's chart sub-stream is not cell data
fn xls_embedded_chart_cache_is_not_cells() {
    let mut s = rec(0x0203, &[cell(0, 0, 0), 1.0f64.to_le_bytes().to_vec()].concat());
    s.extend(bof(0x0020));
    s.extend(rec(0x1065, &[1, 0, 1, 0]));
    s.extend(rec(0x0203, &[cell(0, 0, 0), 99.0f64.to_le_bytes().to_vec()].concat()));
    s.extend(rec(0x0203, &[cell(7, 3, 0), 98.0f64.to_le_bytes().to_vec()].concat()));
    s.extend(rec(0x000A, &[]));
    s.extend(rec(0x0203, &[cell(1, 0, 0), 2.0f64.to_le_bytes().to_vec()].concat()));
    let book = xls(&[], &[], &[0], &s);
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Number(1.0));
    assert_eq!(r.get(1, 0), Value::Number(2.0));
    assert_eq!(r.area().map(|a| (a.last_row, a.last_col)), Some((1, 0)));
}

#[test]
// calamine#343: error codes the format doesn't list read as #VALUE!, not a failure
fn xls_unknown_error_codes() {
    let s = [
        rec(0x0205, &[cell(0, 0, 0), vec![0x03, 1]].concat()),
        rec(0x0205, &[cell(0, 1, 0), vec![0x2B, 1]].concat()),
        rec(0x0205, &[cell(0, 2, 0), vec![0x07, 1]].concat()),
    ]
    .concat();
    let book = xls(&[], &[], &[0], &s);
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Error(CellError::Value));
    assert_eq!(r.get(0, 1), Value::Error(CellError::GettingData));
    assert_eq!(r.get(0, 2), Value::Error(CellError::Div0));
}

#[test]
// calamine#334, #333: the text of a formula result that starts with an apostrophe or is empty
fn xls_formula_text_results() {
    let mut s = rec(0x0006, &[cell(0, 0, 0), vec![0, 0, 0, 0, 0, 0, 0xFF, 0xFF], vec![0; 6]].concat());
    s.extend(rec(0x0207, &ustr("'quoted")));
    s.extend(rec(0x0006, &[cell(0, 1, 0), vec![0, 0, 0, 0, 0, 0, 0xFF, 0xFF], vec![0; 6]].concat()));
    s.extend(rec(0x0207, &ustr("")));
    s.extend(rec(0x0006, &[cell(0, 2, 0), vec![3, 0, 0, 0, 0, 0, 0xFF, 0xFF], vec![0; 6]].concat()));
    let book = xls(&[], &[], &[0], &s);
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Text("'quoted"));
    assert_eq!(r.get(0, 1), Value::Text(""));
    assert_eq!(r.get(0, 2), Value::Text(""));
}

// ---------------------------------------------------------------------------------------------
// Damaged files: errors, never panics
// ---------------------------------------------------------------------------------------------

fn read_everything(bytes: Vec<u8>) {
    let Ok(book) = Workbook::from_bytes(bytes) else { return };
    let names: Vec<String> = book.sheet_names().iter().map(|s| s.to_string()).collect();
    for name in names {
        let _ = book.range(&name);
        let _ = book.range_with_formulas(&name);
        let _ = book.merged_cells(&name);
        if let Ok(mut rows) = book.rows(&name) {
            while let Ok(Some(row)) = rows.next_row() {
                let _ = row.cells().count();
            }
        }
    }
    let _ = book.tables();
}

#[test]
// calamine#818, #764, #714, #550, #199, #174, #481: cut-off and scrambled files
fn truncated_and_scrambled_xlsx_never_panic() {
    let mut p = parts(
        r#"<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" s="1"><f>A1&amp;"x"</f><v>4.5</v></c></row><row r="2"><c r="A2" t="b"><v>1</v></c></row>"#,
    );
    with_sst(&mut p, "<si><t>one</t></si>");
    set(
        &mut p,
        "xl/styles.xml",
        format!(r#"<styleSheet xmlns="{MAIN}"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>"#),
    );
    let good = pack(&p);
    for cut in (0..good.len()).step_by(7) {
        read_everything(good[..cut].to_vec());
    }
    for i in (0..good.len()).step_by(5) {
        let mut bad = good.clone();
        bad[i] ^= 0xFF;
        read_everything(bad);
    }
    // Damage inside the XML parts themselves.
    for (name, xml) in p.clone() {
        for cut in (0..xml.len()).step_by(11) {
            let mut q = p.clone();
            set(&mut q, &name, xml[..cut].to_vec());
            read_everything(pack(&q));
        }
    }
}

#[test]
// calamine#818, #764, #481: cut-off and scrambled .xls files
fn truncated_and_scrambled_xls_never_panic() {
    let mut s = rec(0x0203, &[cell(0, 0, 0), 1.0f64.to_le_bytes().to_vec()].concat());
    s.extend(rec(0x00FD, &[cell(0, 1, 0), 0u32.to_le_bytes().to_vec()].concat()));
    s.extend(rec(0x00E5, &[1u16.to_le_bytes(), 0u16.to_le_bytes(), 1u16.to_le_bytes(), 0u16.to_le_bytes(), 1u16.to_le_bytes()].concat()));
    let stream = xls_stream(&["text"], &[(164, "d-mmm")], &[0, 164], &s);
    for cut in (0..stream.len()).step_by(3) {
        read_everything(compound(&stream[..cut]));
    }
    for i in (0..stream.len()).step_by(2) {
        let mut bad = stream.clone();
        bad[i] ^= 0xFF;
        read_everything(compound(&bad));
    }
    let file = compound(&stream);
    for cut in (0..file.len()).step_by(37) {
        read_everything(file[..cut].to_vec());
    }
    for i in (0..file.len()).step_by(41) {
        let mut bad = file.clone();
        bad[i] ^= 0xFF;
        read_everything(bad);
    }
}
