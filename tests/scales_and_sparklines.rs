//! Data bars, colour scales and sparklines in written workbooks. Made-up data only.

use excel::write::{Color, Rule, SparklineKind, Sparklines, Workbook as Writer};
use excel::{Area, Value, Workbook};

fn months_sheet() -> Writer {
    let mut book = Writer::new();
    let id = book.add_sheet("Month by month").unwrap();
    let sheet = book.sheet(id);
    sheet.write(0, 0, "Person", None).unwrap();
    for (row, values) in [[120.0, 80.5, 0.0, 145.25], [-20.0, 35.0, 60.0, 15.0]].iter().enumerate() {
        let row = row as u32 + 1;
        sheet.write(row, 0, format!("Person {row}").as_str(), None).unwrap();
        for (col, value) in values.iter().enumerate() {
            sheet.write(row, col as u16 + 1, *value, None).unwrap();
        }
    }
    sheet.conditional_format(&[Area::new(1, 1, 2, 4)], Rule::CellIs("lessThan", "0".into(), None), excel::write::Format::new().bold());
    sheet.data_bars(&[Area::new(1, 4, 2, 4)], Color::hex("#7D1A22"));
    sheet.colour_scale(&[Area::new(1, 1, 2, 3)], &[Color::WHITE, Color::hex("#63BE7B")]).unwrap();
    sheet.colour_scale(&[Area::new(1, 1, 2, 3)], &[Color::hex("#F8696B"), Color::WHITE, Color::hex("#63BE7B")]).unwrap();
    sheet
        .add_sparklines(
            Sparklines::new(SparklineKind::Column)
                .at(1, 5, "'Month by month'!B2:E2")
                .at(2, 5, "='Month by month'!$B$3:$E$3")
                .colour(Color::hex("#7D1A22"))
                .negative(Color::hex("#C00000"))
                .high(Color::hex("#1E5B2E"))
                .axis()
                .from_zero(),
        )
        .unwrap();
    sheet
        .add_sparklines(Sparklines::new(SparklineKind::Line).at(1, 6, "'Month by month'!B2:E2").markers(Color::BLACK).line_weight(1.25))
        .unwrap();
    book
}

/// The first worksheet's XML, from the written package.
fn sheet_xml(bytes: &[u8]) -> String {
    part(bytes, "xl/worksheets/sheet1.xml")
}

/// A part of the written package, walked by its local file headers.
fn part(bytes: &[u8], wanted: &str) -> String {
    let u16_at = |i: usize| u16::from_le_bytes([bytes[i], bytes[i + 1]]) as usize;
    let u32_at = |i: usize| u32::from_le_bytes([bytes[i], bytes[i + 1], bytes[i + 2], bytes[i + 3]]) as usize;
    let mut at = 0;
    while bytes[at..].starts_with(b"PK\x03\x04") {
        let (method, size) = (u16_at(at + 8), u32_at(at + 18));
        let (name_len, extra_len) = (u16_at(at + 26), u16_at(at + 28));
        let name = std::str::from_utf8(&bytes[at + 30..at + 30 + name_len]).unwrap();
        let data = &bytes[at + 30 + name_len + extra_len..at + 30 + name_len + extra_len + size];
        if name == wanted {
            let mut xml = String::new();
            if method == 0 {
                xml = String::from_utf8(data.to_vec()).unwrap();
            } else {
                std::io::Read::read_to_string(&mut flate2::read::DeflateDecoder::new(data), &mut xml).unwrap();
            }
            return xml;
        }
        at += 30 + name_len + extra_len + size;
    }
    panic!("no {wanted} with sizes in its header");
}

#[test]
fn data_bars_colour_scales_and_sparklines_are_written_and_the_values_still_read() {
    let bytes = months_sheet().to_bytes().unwrap();
    let book = Workbook::from_bytes(bytes.clone()).unwrap();
    let range = book.range("Month by month").unwrap();
    assert_eq!(range.get(1, 4), Value::Number(145.25));
    assert_eq!(range.get(2, 1), Value::Number(-20.0));

    let xml = sheet_xml(&bytes);
    // The ordinary rule first, then the bars and the scales, priorities running on.
    assert!(xml.contains(r#"<cfRule type="cellIs" dxfId="0" priority="1" operator="lessThan">"#), "{xml}");
    assert!(xml.contains(r#"<conditionalFormatting sqref="E2:E3"><cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF7D1A22"/></dataBar></cfRule></conditionalFormatting>"#));
    assert!(xml.contains(r#"<cfRule type="colorScale" priority="3"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFFFFFF"/><color rgb="FF63BE7B"/></colorScale>"#));
    assert!(xml.contains(r#"<cfRule type="colorScale" priority="4"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/>"#));
    // Sparklines are the worksheet's last element, the last group added first.
    assert!(xml.ends_with("</x14:sparklineGroups></ext></extLst></worksheet>"));
    let line = xml.find(r#"<x14:sparklineGroup lineWeight="1.25" displayEmptyCellsAs="gap" markers="1">"#).unwrap();
    let column =
        xml.find(r#"<x14:sparklineGroup type="column" manualMin="0" displayEmptyCellsAs="gap" high="1" negative="1" displayXAxis="1" minAxisType="custom">"#).unwrap();
    assert!(line < column);
    assert!(xml.contains("<x14:colorSeries rgb=\"FF7D1A22\"/><x14:colorNegative rgb=\"FFC00000\"/>"));
    assert!(xml.contains("<x14:sparkline><xm:f>'Month by month'!B3:E3</xm:f><xm:sqref>F3</xm:sqref></x14:sparkline>"));
    // Conditional formats come before the page setup, as the schema orders them.
    assert!(xml.find("<conditionalFormatting").unwrap() < xml.find("<pageMargins").unwrap());
}

#[test]
fn a_sheet_without_them_has_no_extension_list() {
    let mut book = Writer::new();
    let id = book.add_sheet("Plain").unwrap();
    book.sheet(id).write(0, 0, 1.0, None).unwrap();
    let xml = sheet_xml(&book.to_bytes().unwrap());
    assert!(!xml.contains("extLst"));
    assert!(!xml.contains("conditionalFormatting"));
}

#[test]
fn mistakes_are_refused() {
    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    let sheet = book.sheet(id);
    assert!(sheet.colour_scale(&[Area::new(0, 0, 1, 1)], &[Color::WHITE]).is_err());
    assert!(sheet.colour_scale(&[Area::new(0, 0, 1, 1)], &[Color::WHITE; 4]).is_err());
    sheet.add_sparklines(Sparklines::new(SparklineKind::Line).at(0, 3, "S!A1:C1")).unwrap();
    assert!(sheet.add_sparklines(Sparklines::new(SparklineKind::WinLoss).at(0, 3, "S!A2:C2")).is_err());
    assert!(sheet.add_sparklines(Sparklines::new(SparklineKind::Line).at(1, 3, "  ")).is_err());
}

#[test]
fn xls_and_ods_say_they_cannot_hold_them() {
    assert!(months_sheet().to_bytes_as(excel::FileFormat::Xls).is_err());
    assert!(months_sheet().to_bytes_as(excel::FileFormat::Ods).is_err());
}

#[test]
fn an_unlocked_cell_stays_open_on_a_protected_sheet() {
    let mut book = Writer::new();
    let id = book.add_sheet("Pick").unwrap();
    let open = book.add_format(excel::write::Format::new().unlocked());
    let plain = book.add_format(excel::write::Format::new().bold());
    let sheet = book.sheet(id);
    sheet.protect();
    sheet.write(0, 0, "Choose", Some(plain)).unwrap();
    sheet.write(0, 1, "Person 1", Some(open)).unwrap();
    let bytes = book.to_bytes().unwrap();
    let styles = part(&bytes, "xl/styles.xml");
    assert_eq!(styles.matches(r#"applyProtection="1"><protection locked="0"/></xf>"#).count(), 1, "{styles}");
    assert!(sheet_xml(&bytes).contains("<sheetProtection"));
}
