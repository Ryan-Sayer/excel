//! Editing bugs reported against umya-spreadsheet (MathNya/umya-spreadsheet) that `excel::Editor`
//! could share: saving that loses or corrupts parts, and values Excel can't open. Made-up data only.

use std::io::Read;

use excel::write::{
    Chart, ChartKind, Color, DataValidation, Format, Hyperlink, Image, Note, Rule, Series, Table, TableColumn, Workbook as Writer,
};
use excel::{Area, Editor, NewValue, TableAppend, Value, Workbook};

// ---------------------------------------------------------------- tiny zip helpers

fn crc32(data: &[u8]) -> u32 {
    let mut h = crc32fast::Hasher::new();
    h.update(data);
    h.finalize()
}

/// A package of stored (uncompressed) entries.
fn zip(parts: &[(&str, Vec<u8>)]) -> Vec<u8> {
    let mut out = Vec::new();
    let mut central = Vec::new();
    for (name, data) in parts {
        let offset = out.len() as u32;
        let mut head = Vec::new();
        head.extend_from_slice(&[20, 0, 0, 0, 0, 0, 0, 0, 0x21, 0]);
        head.extend_from_slice(&crc32(data).to_le_bytes());
        head.extend_from_slice(&(data.len() as u32).to_le_bytes());
        head.extend_from_slice(&(data.len() as u32).to_le_bytes());
        head.extend_from_slice(&(name.len() as u16).to_le_bytes());
        head.extend_from_slice(&0u16.to_le_bytes());
        out.extend_from_slice(&0x0403_4b50u32.to_le_bytes());
        out.extend_from_slice(&head);
        out.extend_from_slice(name.as_bytes());
        out.extend_from_slice(data);
        central.extend_from_slice(&0x0201_4b50u32.to_le_bytes());
        central.extend_from_slice(&[20, 0]);
        central.extend_from_slice(&head);
        central.extend_from_slice(&[0; 10]);
        central.extend_from_slice(&offset.to_le_bytes());
        central.extend_from_slice(name.as_bytes());
    }
    let dir = out.len() as u32;
    out.extend_from_slice(&central);
    out.extend_from_slice(&0x0605_4b50u32.to_le_bytes());
    out.extend_from_slice(&[0; 4]);
    out.extend_from_slice(&(parts.len() as u16).to_le_bytes());
    out.extend_from_slice(&(parts.len() as u16).to_le_bytes());
    out.extend_from_slice(&(central.len() as u32).to_le_bytes());
    out.extend_from_slice(&dir.to_le_bytes());
    out.extend_from_slice(&[0, 0]);
    out
}

fn u16_at(b: &[u8], i: usize) -> usize {
    u16::from_le_bytes([b[i], b[i + 1]]) as usize
}
fn u32_at(b: &[u8], i: usize) -> usize {
    u32::from_le_bytes([b[i], b[i + 1], b[i + 2], b[i + 3]]) as usize
}

/// Every entry as (name, uncompressed bytes), in package order.
fn unzip(b: &[u8]) -> Vec<(String, Vec<u8>)> {
    let end = (0..=b.len() - 22).rev().find(|&i| u32_at(b, i) == 0x0605_4b50).expect("end of directory");
    let count = u16_at(b, end + 10);
    let mut at = u32_at(b, end + 16);
    let mut out = Vec::new();
    for _ in 0..count {
        let method = u16_at(b, at + 10);
        let comp = u32_at(b, at + 20);
        let (nl, el, cl) = (u16_at(b, at + 28), u16_at(b, at + 30), u16_at(b, at + 32));
        let local = u32_at(b, at + 42);
        let name = String::from_utf8(b[at + 46..at + 46 + nl].to_vec()).unwrap();
        let start = local + 30 + u16_at(b, local + 26) + u16_at(b, local + 28);
        let raw = &b[start..start + comp];
        let data = if method == 0 {
            raw.to_vec()
        } else {
            let mut v = Vec::new();
            flate2::read::DeflateDecoder::new(raw).read_to_end(&mut v).unwrap();
            v
        };
        out.push((name, data));
        at += 46 + nl + el + cl;
    }
    out
}

fn part(b: &[u8], name: &str) -> Vec<u8> {
    unzip(b).into_iter().find(|(n, _)| n == name).unwrap_or_else(|| panic!("no part {name}")).1
}

fn text(b: &[u8], name: &str) -> String {
    String::from_utf8(part(b, name)).unwrap()
}

fn names(b: &[u8]) -> Vec<String> {
    unzip(b).into_iter().map(|(n, _)| n).collect()
}

// ---------------------------------------------------------------- hand-assembled workbooks

const CT: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#;
const ROOT_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#;
const WB_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
const WB: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;

fn sheet(body: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{body}</worksheet>"#
    )
}

/// The five parts every package needs, around the given sheet and workbook XML, plus extras.
fn package(sheet_xml: &str, workbook_xml: &str, extra: &[(&str, Vec<u8>)]) -> Vec<u8> {
    package_with_rels(sheet_xml, workbook_xml, WB_RELS, extra)
}

fn package_with_rels(sheet_xml: &str, workbook_xml: &str, wb_rels: &str, extra: &[(&str, Vec<u8>)]) -> Vec<u8> {
    let mut parts: Vec<(&str, Vec<u8>)> = vec![
        ("[Content_Types].xml", CT.as_bytes().to_vec()),
        ("_rels/.rels", ROOT_RELS.as_bytes().to_vec()),
        ("xl/workbook.xml", workbook_xml.as_bytes().to_vec()),
        ("xl/_rels/workbook.xml.rels", wb_rels.as_bytes().to_vec()),
        ("xl/worksheets/sheet1.xml", sheet_xml.as_bytes().to_vec()),
    ];
    parts.extend(extra.iter().map(|(n, d)| (*n, d.clone())));
    zip(&parts)
}

fn simple(body: &str) -> Vec<u8> {
    package(&sheet(body), WB, &[])
}

fn sheet1(bytes: &[u8]) -> String {
    text(bytes, "xl/worksheets/sheet1.xml")
}

// ---------------------------------------------------------------- a rich workbook from the writer

/// A solid-colour PNG small enough to build by hand (stored deflate block).
fn tiny_png(w: u32, h: u32) -> Vec<u8> {
    fn crc(data: &[u8]) -> u32 {
        crc32(data)
    }
    let mut raw = Vec::new();
    for _ in 0..h {
        raw.push(0);
        raw.extend(std::iter::repeat_n([200u8, 40, 40], w as usize).flatten());
    }
    let mut z = vec![0x78, 0x01, 1];
    z.extend_from_slice(&(raw.len() as u16).to_le_bytes());
    z.extend_from_slice(&(!(raw.len() as u16)).to_le_bytes());
    z.extend_from_slice(&raw);
    let (mut a, mut b) = (1u32, 0u32);
    for &x in &raw {
        a = (a + x as u32) % 65_521;
        b = (b + a) % 65_521;
    }
    z.extend_from_slice(&(b << 16 | a).to_be_bytes());
    let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
    let mut ihdr = Vec::new();
    ihdr.extend_from_slice(&w.to_be_bytes());
    ihdr.extend_from_slice(&h.to_be_bytes());
    ihdr.extend_from_slice(&[8, 2, 0, 0, 0]);
    for (kind, body) in [(&b"IHDR"[..], ihdr), (b"IDAT", z), (b"IEND", Vec::new())] {
        png.extend_from_slice(&(body.len() as u32).to_be_bytes());
        let mut both = kind.to_vec();
        both.extend_from_slice(&body);
        png.extend_from_slice(&both);
        png.extend_from_slice(&crc(&both).to_be_bytes());
    }
    png
}

fn rich() -> Vec<u8> {
    let mut wb = Writer::new();
    let bold = wb.add_format(Format::new().bold().fill(Color::hex("#FFF2CC")));
    let money = wb.add_format(Format::new().num_format("#,##0.00"));
    let one = wb.add_sheet("Data").unwrap();
    let two = wb.add_sheet("Other").unwrap();
    {
        let s = wb.sheet(one);
        s.add_table(Table::new("Sales", Area::new(0, 0, 3, 1), vec![TableColumn::new("Month"), TableColumn::new("Rand").format(money)]))
            .unwrap();
        for (i, (m, v)) in [("Jan", 10.0), ("Feb", 20.0), ("Mar", 15.0)].iter().enumerate() {
            s.write(i as u32 + 1, 0, *m, Some(bold)).unwrap().write(i as u32 + 1, 1, *v, Some(money)).unwrap();
        }
        s.hyperlink(8, 0, Hyperlink::url("https://example.com/a").text("Example"), None).unwrap();
        s.note(9, 0, Note::new("Check this")).unwrap();
        s.data_validation(DataValidation::list_of(Area::new(1, 3, 20, 3), &["Yes", "No"]));
        s.conditional_format(&[Area::new(1, 1, 3, 1)], Rule::Expression("=B2>12".into()), Format::new().fill(Color::hex("#FFC7CE")));
        s.insert_image(12, 3, Image::from_bytes(tiny_png(20, 10)).unwrap());
        s.insert_chart(0, 4, Chart::new(ChartKind::Column).series(Series::new("B2:B4").categories("A2:A4")).title("Sales")).unwrap();
        s.merge(Area::new(14, 0, 14, 2)).freeze_panes(1, 0);
        s.set_column_width(0, 1, 18.0);
    }
    wb.sheet(two).write(0, 0, "untouched", None).unwrap();
    wb.define_name("Months", "=Data!$A$2:$A$4");
    wb.set_active(two);
    wb.to_bytes().unwrap()
}

// umya-spreadsheet#364, #281, #102, #104, #285, #208, #90, #103, #19, #77, #267, #188: saving lost charts,
// images, notes, validations, conditional formats and defined names. An edit must leave every part it
// has no reason to touch byte for byte as it was.
#[test]
fn an_edit_leaves_every_other_part_byte_identical() {
    let before = rich();
    let mut ed = Editor::from_bytes(before.clone()).unwrap();
    ed.set_cell("Data", 20, 0, "below everything").unwrap();
    ed.set_cell("Data", 1, 3, "Yes").unwrap();
    let after = ed.to_bytes().unwrap();
    let (b, a) = (unzip(&before), unzip(&after));
    assert_eq!(b.iter().map(|e| &e.0).collect::<Vec<_>>(), a.iter().map(|e| &e.0).collect::<Vec<_>>(), "same parts, same order");
    let mut changed = Vec::new();
    for ((name, old), (_, new)) in b.iter().zip(&a) {
        if old != new {
            changed.push(name.as_str());
        }
    }
    assert_eq!(changed, ["xl/worksheets/sheet1.xml"], "only the edited sheet changes");
    // The sheet differs only inside sheetData and the dimension: everything after it (merge cells,
    // validations, conditional formats, hyperlinks, drawing and note relationships) is the same.
    let (old, new) = (text(&before, "xl/worksheets/sheet1.xml"), text(&after, "xl/worksheets/sheet1.xml"));
    let tail = |s: &str| s[s.find("</sheetData>").unwrap()..].to_string();
    assert_eq!(tail(&old), tail(&new));
    for marker in ["<drawing ", "<legacyDrawing ", "<hyperlinks>", "<dataValidations", "<conditionalFormatting", "<mergeCells"] {
        assert!(new.contains(marker), "{marker} lost");
    }
    // The workbook part (views, names, the active tab) is as it was.
    let (old, new) = (text(&before, "xl/workbook.xml"), text(&after, "xl/workbook.xml"));
    assert_eq!(new, old, "the writer already asks for a recalculation, so nothing changes");
    let book = Workbook::from_bytes(after).unwrap();
    assert_eq!(book.range("Data").unwrap().get(20, 0), Value::Text("below everything"));
    assert_eq!(book.defined_names()[0].name, "Months");
}

// umya-spreadsheet#279: a NaN or infinite number is written as `NaN` / `inf` in `<v>`, which Excel
// cannot open. The writer refuses these; the editor must too.
#[test]
fn nan_and_infinity_are_refused() {
    let mut ed = Editor::from_bytes(simple("<sheetData/>")).unwrap();
    assert!(ed.set_cell("Sheet1", 0, 0, f64::NAN).is_err());
    assert!(ed.set_cell("Sheet1", 0, 0, f64::INFINITY).is_err());
    assert!(ed.set_cell("Sheet1", 0, 0, NewValue::Date(f64::NEG_INFINITY)).is_err());
    assert!(ed.set_cell("Sheet1", 0, 0, 1.5).is_ok());
}

// umya-spreadsheet#251: writing outside the sheet (row 0 there; the edge is row 1,048,576 and column
// XFE here) makes a file Excel rejects.
#[test]
fn cells_outside_the_sheet_are_refused() {
    let mut ed = Editor::from_bytes(simple("<sheetData/>")).unwrap();
    assert!(ed.set_cell("Sheet1", 1_048_576, 0, 1.0).is_err());
    assert!(ed.set_cell("Sheet1", 0, 16_384, 1.0).is_err());
    assert!(ed.set_cell("Sheet1", 1_048_575, 16_383, 1.0).is_ok());
}

// umya-spreadsheet#279 and the writer's own rule: text over 32,767 characters can't be in a cell.
#[test]
fn text_longer_than_a_cell_can_hold_is_refused() {
    let mut ed = Editor::from_bytes(simple("<sheetData/>")).unwrap();
    assert!(ed.set_cell("Sheet1", 0, 0, "x".repeat(32_768)).is_err());
    assert!(ed.set_cell("Sheet1", 0, 0, "x".repeat(32_767)).is_ok());
}

// umya-spreadsheet#279 through a table append.
#[test]
fn a_table_append_refuses_nan() {
    let mut ed = Editor::from_bytes(rich()).unwrap();
    assert!(ed.append("Sales", TableAppend::new().set("Rand", f64::NAN)).is_err());
}

// umya-spreadsheet#370, #366: worksheets whose elements carry a namespace prefix. New cells must
// carry it too, or they land in no namespace and Excel drops or rejects them.
#[test]
fn a_prefixed_worksheet_gets_prefixed_new_cells() {
    let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:dimension ref="A1"/><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row></x:sheetData></x:worksheet>"#;
    let mut ed = Editor::from_bytes(package(sheet_xml, WB, &[])).unwrap();
    ed.set_cell("Sheet1", 0, 1, "hello").unwrap();
    ed.set_cell("Sheet1", 0, 2, 2.5).unwrap();
    ed.set_cell("Sheet1", 1, 0, NewValue::Formula("=A1*2".into())).unwrap();
    let out = ed.to_bytes().unwrap();
    let xml = sheet1(&out);
    assert!(!xml.contains("<c ") && !xml.contains("<v>") && !xml.contains("<is>") && !xml.contains("<f>"), "{xml}");
    let book = Workbook::from_bytes(out).unwrap();
    let range = book.range("Sheet1").unwrap();
    assert_eq!(range.get(0, 1), Value::Text("hello"));
    assert_eq!(range.get(0, 2), Value::Number(2.5));
}

// umya-spreadsheet#220, #181: a value written into an empty cell of a formatted column (or row)
// takes the column's (or row's) format, as typing in Excel does, instead of falling back to General.
#[test]
fn a_new_cell_takes_its_columns_and_rows_style() {
    let body = r#"<cols><col min="2" max="2" width="12" style="3" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="3" s="5" customFormat="1"><c r="A3"><v>2</v></c></row></sheetData>"#;
    let mut ed = Editor::from_bytes(simple(body)).unwrap();
    ed.set_cell("Sheet1", 0, 1, 7.0).unwrap(); // B1: column style 3
    ed.set_cell("Sheet1", 1, 1, 8.0).unwrap(); // B2: new row, column style 3
    ed.set_cell("Sheet1", 2, 1, 9.0).unwrap(); // B3: row style 5 beats the column's
    ed.set_cell("Sheet1", 0, 2, 10.0).unwrap(); // C1: no style anywhere
    let xml = sheet1(&ed.to_bytes().unwrap());
    assert!(xml.contains(r#"<c r="B1" s="3">"#), "{xml}");
    assert!(xml.contains(r#"<c r="B2" s="3">"#), "{xml}");
    assert!(xml.contains(r#"<c r="B3" s="5">"#), "{xml}");
    assert!(xml.contains(r#"<c r="C1">"#), "{xml}");
}

// umya-spreadsheet#288, #301: .xlsm macros must survive an edit with their content types.
#[test]
fn a_macro_workbook_keeps_its_macros_and_content_types() {
    let ct = CT
        .replace("spreadsheetml.sheet.main+xml", "ms-excel.sheet.macroEnabled.main+xml")
        .replace("</Types>", r#"<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>"#);
    let wb_rels = WB_RELS.replace(
        "</Relationships>",
        r#"<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>"#,
    );
    let vba: Vec<u8> = (0..3000u32).map(|i| (i * 7 % 251) as u8).collect();
    let bytes = zip(&[
        ("[Content_Types].xml", ct.clone().into_bytes()),
        ("_rels/.rels", ROOT_RELS.as_bytes().to_vec()),
        ("xl/workbook.xml", WB.as_bytes().to_vec()),
        ("xl/_rels/workbook.xml.rels", wb_rels.clone().into_bytes()),
        ("xl/worksheets/sheet1.xml", sheet("<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>").into_bytes()),
        ("xl/vbaProject.bin", vba.clone()),
    ]);
    let mut ed = Editor::from_bytes(bytes).unwrap();
    ed.set_cell("Sheet1", 0, 0, 2.0).unwrap();
    let out = ed.to_bytes().unwrap();
    assert_eq!(part(&out, "xl/vbaProject.bin"), vba);
    assert_eq!(text(&out, "[Content_Types].xml"), ct);
    assert_eq!(text(&out, "xl/_rels/workbook.xml.rels"), wb_rels);
    assert!(Workbook::from_bytes(out).is_ok());
}

// umya-spreadsheet#146, #217, #228: sheet protection, hidden sheets and which tab is active survive.
#[test]
fn sheet_state_protection_and_views_survive() {
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0" firstSheet="0" tabRatio="600"/></bookViews><sheets><sheet name="Sheet1" sheetId="1" state="hidden" r:id="rId1"/></sheets><definedNames><definedName name="Rng" localSheetId="0">Sheet1!$A$1:$B$2</definedName><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Sheet1!$A$1:$B$2</definedName></definedNames><calcPr calcId="191029"/></workbook>"#;
    let sheet_xml = sheet(
        r#"<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><sheetProtection sheet="1" objects="1" scenarios="1" password="CC1A"/>"#,
    );
    let mut ed = Editor::from_bytes(package(&sheet_xml, wb_xml, &[])).unwrap();
    ed.set_cell("Sheet1", 0, 1, 2.0).unwrap();
    let out = ed.to_bytes().unwrap();
    assert_eq!(
        text(&out, "xl/workbook.xml"),
        wb_xml.replace(r#"<calcPr calcId="191029"/>"#, r#"<calcPr fullCalcOnLoad="1" calcId="191029"/>"#)
    );
    let xml = sheet1(&out);
    assert!(xml.contains(r#"<sheetProtection sheet="1" objects="1" scenarios="1" password="CC1A"/>"#));
    assert!(xml.contains(r#"<sheetView tabSelected="1" workbookViewId="0"/>"#));
}

// umya-spreadsheet#297, #289: external links and the theme are copied, not rebuilt.
#[test]
fn external_links_theme_and_custom_xml_are_copied_exactly() {
    let wb_xml = WB.replace("</sheets>", r#"</sheets><externalReferences><externalReference r:id="rId7"/></externalReferences>"#);
    let wb_rels = WB_RELS.replace(
        "</Relationships>",
        r#"<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/><Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>"#,
    );
    let ext = br#"<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook/></externalLink>"#.to_vec();
    let theme = (0..5000u32).map(|i| b"<a:theme>"[(i % 9) as usize]).collect::<Vec<u8>>();
    let custom = "<root>\u{e9}\u{4e16}</root>".as_bytes().to_vec();
    let bytes = zip(&[
        ("[Content_Types].xml", CT.as_bytes().to_vec()),
        ("_rels/.rels", ROOT_RELS.as_bytes().to_vec()),
        ("xl/workbook.xml", wb_xml.into_bytes()),
        ("xl/_rels/workbook.xml.rels", wb_rels.into_bytes()),
        ("xl/worksheets/sheet1.xml", sheet("<sheetData/>").into_bytes()),
        ("xl/externalLinks/externalLink1.xml", ext.clone()),
        ("xl/theme/theme1.xml", theme.clone()),
        ("customXml/item1.xml", custom.clone()),
    ]);
    let mut ed = Editor::from_bytes(bytes).unwrap();
    ed.set_cell("Sheet1", 4, 4, "x").unwrap();
    let out = ed.to_bytes().unwrap();
    assert_eq!(part(&out, "xl/externalLinks/externalLink1.xml"), ext);
    assert_eq!(part(&out, "xl/theme/theme1.xml"), theme);
    assert_eq!(part(&out, "customXml/item1.xml"), custom);
    // fullCalcOnLoad goes after externalReferences, where the schema puts calcPr
    let wbx = text(&out, "xl/workbook.xml");
    assert!(wbx.contains(r#"</externalReferences><calcPr fullCalcOnLoad="1"/>"#), "{wbx}");
}

// Excel rebuilds the calculation chain, but one that lists the wrong cells makes it repair the file:
// the part, its relationship and its content type go together.
#[test]
fn the_calc_chain_is_dropped_whole() {
    let ct = CT.replace("</Types>", r#"<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>"#);
    let wb_rels = WB_RELS.replace(
        "</Relationships>",
        r#"<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>"#,
    );
    let bytes = zip(&[
        ("[Content_Types].xml", ct.into_bytes()),
        ("_rels/.rels", ROOT_RELS.as_bytes().to_vec()),
        ("xl/workbook.xml", WB.as_bytes().to_vec()),
        ("xl/_rels/workbook.xml.rels", wb_rels.into_bytes()),
        ("xl/worksheets/sheet1.xml", sheet(r#"<sheetData><row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row></sheetData>"#).into_bytes()),
        (
            "xl/calcChain.xml",
            br#"<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="A1" i="1"/></calcChain>"#.to_vec(),
        ),
    ]);
    let mut ed = Editor::from_bytes(bytes).unwrap();
    ed.set_cell("Sheet1", 0, 0, 5.0).unwrap();
    let out = ed.to_bytes().unwrap();
    assert!(!names(&out).iter().any(|n| n.contains("calcChain")));
    assert!(!text(&out, "xl/_rels/workbook.xml.rels").contains("calcChain"));
    assert!(!text(&out, "[Content_Types].xml").contains("calcChain"));
    assert!(text(&out, "xl/workbook.xml").contains("fullCalcOnLoad=\"1\""));
}

// umya-spreadsheet#363: a table that had no autoFilter must not gain one when it grows.
#[test]
fn growing_a_table_without_a_filter_adds_no_filter() {
    let mut wb = Writer::new();
    let s = wb.add_sheet("S").unwrap();
    wb.sheet(s)
        .add_table(Table::new("T", Area::new(0, 0, 2, 1), vec![TableColumn::new("a"), TableColumn::new("b")]).without_filter())
        .unwrap();
    wb.sheet(s).write(1, 0, "x", None).unwrap().write(2, 0, "y", None).unwrap();
    let mut ed = Editor::from_bytes(wb.to_bytes().unwrap()).unwrap();
    ed.append("T", TableAppend::new().set("a", "z").set("b", 1.0)).unwrap();
    let out = ed.to_bytes().unwrap();
    let xml = text(&out, "xl/tables/table1.xml");
    assert!(!xml.contains("autoFilter"), "{xml}");
    assert!(xml.contains(r#"ref="A1:B4""#), "{xml}");
}

// umya-spreadsheet#128, #8: a cell that already holds shared text is replaced by new text (same
// text, other text, or only spaces) and the string table stays exactly as it was.
#[test]
fn editing_a_shared_string_cell_keeps_the_string_table() {
    let mut wb = Writer::new();
    let s = wb.add_sheet("S").unwrap();
    wb.sheet(s).write(0, 0, "alpha", None).unwrap().write(1, 0, "alpha", None).unwrap().write(2, 0, "beta", None).unwrap();
    let before = wb.to_bytes().unwrap();
    let mut ed = Editor::from_bytes(before.clone()).unwrap();
    ed.set_cell("S", 0, 0, "beta").unwrap(); // text already in the table
    ed.set_cell("S", 1, 0, "  ").unwrap(); // only spaces
    ed.set_cell("S", 2, 0, "brand new & <odd>").unwrap(); // new text
    ed.set_cell("S", 3, 0, "").unwrap(); // empty text
    let out = ed.to_bytes().unwrap();
    assert_eq!(part(&out, "xl/sharedStrings.xml"), part(&before, "xl/sharedStrings.xml"));
    let book = Workbook::from_bytes(out).unwrap();
    let r = book.range("S").unwrap();
    assert_eq!(r.get(0, 0), Value::Text("beta"));
    assert_eq!(r.get(1, 0), Value::Text("  "));
    assert_eq!(r.get(2, 0), Value::Text("brand new & <odd>"));
}

// umya-spreadsheet#292: a formula keeps its semicolons (they are separators only in some locales).
#[test]
fn formulas_keep_their_semicolons() {
    let mut ed = Editor::from_bytes(simple("<sheetData/>")).unwrap();
    ed.set_cell("Sheet1", 0, 0, NewValue::Formula(r#"=A2&";"&A3"#.into())).unwrap();
    let xml = sheet1(&ed.to_bytes().unwrap());
    assert!(xml.contains(r#"<f>A2&amp;&quot;;&quot;&amp;A3</f>"#), "{xml}");
}

// umya-spreadsheet#143: a sheet whose name holds `&` is found, edited, and its name is not re-escaped.
#[test]
fn a_sheet_with_an_ampersand_in_its_name_edits_cleanly() {
    let mut wb = Writer::new();
    let s = wb.add_sheet("R&D <2026>").unwrap();
    wb.sheet(s).write(0, 0, 1.0, None).unwrap();
    let mut ed = Editor::from_bytes(wb.to_bytes().unwrap()).unwrap();
    ed.set_cell("R&D <2026>", 0, 1, 2.0).unwrap();
    let out = ed.to_bytes().unwrap();
    assert!(text(&out, "xl/workbook.xml").contains("R&amp;D &lt;2026&gt;"));
    assert_eq!(Workbook::from_bytes(out).unwrap().range("R&D <2026>").unwrap().get(0, 1), Value::Number(2.0));
}

// umya-spreadsheet#60, #64, #310: files saved by LibreOffice or Google Sheets (verbose row
// attributes, self-closing rows, cells without a style, no dimension) edit without damage.
#[test]
fn libreoffice_and_google_style_rows_edit_cleanly() {
    let body = r#"<sheetData><row r="1" customFormat="false" ht="12.8" hidden="false" customHeight="false" outlineLevel="0" collapsed="false"><c r="A1" s="0" t="s"><v>0</v></c><c r="C1" s="4" t="n"><v>3</v></c></row><row r="2" s="2" customFormat="true"/><row r="4" spans="1:3" x14ac:dyDescent="0.25"><c r="B4"><v>1</v></c></row></sheetData>"#;
    let ss = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>hi</t></si></sst>"#;
    let sheet_xml =
        sheet(body).replace("<worksheet ", r#"<worksheet xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" "#);
    let rels = WB_RELS.replace(
        "</Relationships>",
        r#"<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>"#,
    );
    let extra = [("xl/sharedStrings.xml", ss.as_bytes().to_vec())];
    let mut ed = Editor::from_bytes(package_with_rels(&sheet_xml, WB, &rels, &extra)).unwrap();
    ed.set_cell("Sheet1", 0, 1, "between").unwrap(); // between A1 and C1
    ed.set_cell("Sheet1", 1, 0, 5.0).unwrap(); // into the self-closing row
    ed.set_cell("Sheet1", 2, 0, true).unwrap(); // a row that did not exist, between two that do
    ed.set_cell("Sheet1", 3, 0, 1.0).unwrap(); // before B4
    let xml = sheet1(&ed.to_bytes().unwrap());
    let a = xml.find(r#"r="A1""#).unwrap();
    let b = xml.find(r#"r="B1""#).unwrap();
    let c = xml.find(r#"r="C1""#).unwrap();
    assert!(a < b && b < c, "{xml}");
    assert!(xml.contains(r#"<row r="2" s="2" customFormat="true">"#), "{xml}");
    assert!(xml.contains(r#"<c r="A2" s="2">"#), "row style reaches the new cell: {xml}");
    let rows: Vec<usize> = ["r=\"1\"", "r=\"2\"", "r=\"3\"", "r=\"4\""].iter().map(|m| xml.find(&format!("<row {m}")).unwrap()).collect();
    assert!(rows.windows(2).all(|w| w[0] < w[1]), "{xml}");
    let book = Workbook::from_bytes(package_with_rels(&xml, WB, &rels, &extra)).unwrap();
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(0, 0), Value::Text("hi"));
    assert_eq!(r.get(0, 1), Value::Text("between"));
    assert_eq!(r.get(0, 2), Value::Number(3.0));
    assert_eq!(r.get(2, 0), Value::Bool(true));
    assert_eq!(r.get(3, 0), Value::Number(1.0));
    assert_eq!(r.get(3, 1), Value::Number(1.0));
}

// umya-spreadsheet#194, #187, #150: formulas next to an edited cell, shared ones included, still read
// back with their text; changing the cell that owns a shared formula is refused, not mangled.
#[test]
fn shared_formulas_next_to_an_edit_survive() {
    let mut wb = Writer::new();
    let s = wb.add_sheet("S").unwrap();
    wb.set_shared_formulas(true);
    for r in 0..6u32 {
        wb.sheet(s).write(r, 0, r as f64, None).unwrap();
        wb.sheet(s).formula(r, 1, &format!("=A{}*2", r + 1), None, (r * 2) as f64).unwrap();
    }
    let bytes = wb.to_bytes().unwrap();
    let mut ed = Editor::from_bytes(bytes.clone()).unwrap();
    ed.set_cell("S", 3, 1, 99.0).unwrap();
    let out = ed.to_bytes().unwrap();
    let book = Workbook::from_bytes(out).unwrap();
    let r = book.range_with_formulas("S").unwrap();
    assert_eq!(r.get(3, 1), Value::Number(99.0));
    for row in [0u32, 1, 2, 4, 5] {
        assert_eq!(r.formula(row, 1).map(str::to_string), Some(format!("A{}*2", row + 1)), "row {row}");
    }
    let mut ed = Editor::from_bytes(bytes).unwrap();
    ed.set_cell("S", 0, 1, 1.0).unwrap();
    // either refused or done right; never a broken shared group
    if let Ok(out) = ed.to_bytes() {
        let book = Workbook::from_bytes(out).unwrap();
        let r = book.range_with_formulas("S").unwrap();
        for row in 1..6u32 {
            assert_eq!(r.formula(row, 1).map(str::to_string), Some(format!("A{}*2", row + 1)), "row {row}");
        }
    }
}

// umya-spreadsheet#108, #82, #24: a big sheet edits fast and does not balloon.
#[test]
fn a_large_sheet_edits_without_growing_much() {
    let mut body = String::from("<sheetData>");
    for r in 1..=60_000u32 {
        body.push_str(&format!(r#"<row r="{r}"><c r="A{r}"><v>{r}</v></c><c r="B{r}" t="inlineStr"><is><t>row {r}</t></is></c></row>"#));
    }
    body.push_str("</sheetData>");
    let big = simple(&body);
    let mut ed = Editor::from_bytes(big.clone()).unwrap();
    ed.set_cell("Sheet1", 59_999, 0, -1.0).unwrap();
    ed.set_cell("Sheet1", 60_000, 0, "after the end").unwrap();
    let out = ed.to_bytes().unwrap();
    assert!(out.len() < big.len(), "{} vs {}", out.len(), big.len());
    let book = Workbook::from_bytes(out).unwrap();
    let r = book.range("Sheet1").unwrap();
    assert_eq!(r.get(59_999, 0), Value::Number(-1.0));
    assert_eq!(r.get(60_000, 0), Value::Text("after the end"));
    assert_eq!(r.get(30_000, 1), Value::Text("row 30001"));
}

// umya-spreadsheet#90, #208: validations and conditional formats that cover a table follow it down.
#[test]
fn validations_and_formats_over_a_table_follow_it() {
    let mut wb = Writer::new();
    let s = wb.add_sheet("S").unwrap();
    {
        let w = wb.sheet(s);
        w.add_table(Table::new("T", Area::new(0, 0, 2, 1), vec![TableColumn::new("a"), TableColumn::new("b")])).unwrap();
        w.write(1, 0, "x", None).unwrap().write(2, 0, "y", None).unwrap();
        w.data_validation(DataValidation::list_of(Area::new(1, 0, 2, 0), &["x", "y"]));
        w.conditional_format(&[Area::new(1, 1, 2, 1)], Rule::Expression("=B2>1".into()), Format::new().bold());
    }
    let mut ed = Editor::from_bytes(wb.to_bytes().unwrap()).unwrap();
    ed.append("T", TableAppend::new().set("a", "x").set("b", 2.0)).unwrap();
    let xml = sheet1_of(&ed.to_bytes().unwrap(), "xl/worksheets/sheet1.xml");
    assert!(xml.contains(r#"sqref="A2:A4""#), "{xml}");
    assert!(xml.contains(r#"sqref="B2:B4""#), "{xml}");
}

fn sheet1_of(b: &[u8], name: &str) -> String {
    text(b, name)
}
