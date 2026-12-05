//! OpenDocument spreadsheets: reading fixtures made by Excel and by hand, and writing then reading back.
//! Made-up data only.

use excel::write::{Align, BorderStyle, Color, Format, Workbook as Writer};
use excel::{Area, CellError, Error, FileFormat, Value, Visibility, Workbook};

fn round_trip(w: &mut Writer) -> Workbook {
    let bytes = w.to_bytes_as(FileFormat::Ods).unwrap();
    Workbook::from_bytes(bytes).unwrap()
}

#[test]
fn values_round_trip() {
    let mut w = Writer::new();
    let money = w.add_format(Format::new().num_format("#,##0.00"));
    let pct = w.add_format(Format::new().num_format("0.0%"));
    let date = w.add_format(Format::new().num_format("yyyy-mm-dd"));
    let when = w.add_format(Format::new().num_format("dd mmm yyyy hh:mm"));
    let time = w.add_format(Format::new().num_format("hh:mm:ss"));
    let id = w.add_sheet("Data").unwrap();
    let s = w.sheet(id);
    s.write(0, 0, "Item", None).unwrap().write(0, 1, "Price", None).unwrap();
    s.write(1, 0, "Pen & <ink>", None).unwrap().write(1, 1, 1234.5, Some(money)).unwrap();
    s.write(2, 0, true, None).unwrap().write(2, 1, 0.256, Some(pct)).unwrap();
    s.write(3, 0, excel::date::serial(2026, 11, 1), Some(date)).unwrap();
    s.write(3, 1, excel::date::serial_time(2026, 11, 1, 8, 30, 15.0), Some(when)).unwrap();
    s.write(4, 0, 0.75, Some(time)).unwrap();
    s.write(4, 1, excel::write::CellValue::Error(CellError::Div0), None).unwrap();
    let book = round_trip(&mut w);
    assert_eq!(book.format(), FileFormat::Ods);
    let r = book.range("Data").unwrap();
    assert_eq!(r.get(1, 0), Value::Text("Pen & <ink>"));
    assert_eq!(r.get(1, 1), Value::Number(1234.5));
    assert_eq!(book.number_format(r.style(1, 1)), "#,##0.00");
    assert_eq!(r.get(2, 0), Value::Bool(true));
    assert_eq!(book.number_format(r.style(2, 1)), "0.0%");
    assert_eq!(r.get(3, 0), Value::Date(excel::date::serial(2026, 11, 1)));
    assert_eq!(r.get(4, 0), Value::Date(0.75));
}

/// A workbook that uses most of what the writer can put in an `.ods`.
fn rich_workbook() -> Writer {
    let mut w = Writer::new();
    let head = w.add_format(Format::new().bold().font_color(Color::rgb(0xFFFFFF)).fill(Color::rgb(0x1F4E79)).align(Align::Center));
    let money = w.add_format(Format::new().num_format("\"R\" #,##0.00;[Red]-\"R\" #,##0.00").border(BorderStyle::Thin, None));
    let pct = w.add_format(Format::new().num_format("0%").italic());
    let date = w.add_format(Format::new().num_format("dd mmm yyyy"));
    let wrap =
        w.add_format(Format::new().wrap().font("Arial").font_size(14.0).border_bottom(BorderStyle::Double, Some(Color::rgb(0xFF0000))));
    let sales = w.add_sheet("Sales").unwrap();
    {
        let s = w.sheet(sales);
        s.write(0, 0, "Quarterly sales", Some(head)).unwrap();
        s.merge(Area::new(0, 0, 0, 2));
        s.write(1, 0, "Region", Some(head)).unwrap().write(1, 1, "Amount", Some(head)).unwrap().write(1, 2, "Share", Some(head)).unwrap();
        s.write(2, 0, "North  west", None).unwrap().write(2, 1, 1500.5, Some(money)).unwrap().write(2, 2, 0.6, Some(pct)).unwrap();
        s.write(3, 0, "South", None).unwrap().write(3, 1, -250.0, Some(money)).unwrap().write(3, 2, 0.4, Some(pct)).unwrap();
        s.formula(4, 1, "=SUM(B3:B4)", Some(money), 1250.5).unwrap();
        s.formula(4, 2, "=IF(B5>1000,\"big\",\"small\")", None, "big").unwrap();
        s.formula(5, 2, "=1/0", None, excel::write::CellValue::Error(CellError::Div0)).unwrap();
        s.write(6, 0, "line one\nline two\ttabbed", Some(wrap)).unwrap();
        s.write(7, 0, excel::date::serial(2026, 12, 5), Some(date)).unwrap();
        s.write(8, 0, excel::write::CellValue::Error(CellError::NotAvailable), None).unwrap();
        s.set_column_width(0, 0, 18.0).set_column_width(1, 2, 12.5).set_row_height(1, 24.0).hide_row(9);
        s.write(0, 3, "hidden col", None).unwrap().hide_columns(3, 3);
        s.write(10, 0, "tall", None).unwrap().write(11, 2, "beside", None).unwrap();
        s.merge(Area::new(10, 0, 12, 1));
        s.set_tab_color(Color::rgb(0x00AA00));
        s.freeze_panes(2, 0);
        s.set_zoom(120);
    }
    let hidden = w.add_sheet("Notes & 'old' list").unwrap();
    w.sheet(hidden).write(0, 0, "secret", None).unwrap().hide();
    w.define_name("Amounts", "Sales!$B$3:$B$4");
    w.define_name("Total", "Sales!$B$5*2");
    w
}

#[test]
#[ignore = "writes a sample for checking in Excel: set ODS_OUT"]
fn write_sample() {
    let path = std::env::var("ODS_OUT").unwrap();
    rich_workbook().save_as(path, FileFormat::Ods).unwrap();
}

#[test]
fn rich_round_trip() {
    let mut w = rich_workbook();
    let book = round_trip(&mut w);
    assert_eq!(book.sheet_names(), ["Sales", "Notes & 'old' list"]);
    assert_eq!(book.sheets()[1].visibility, Visibility::Hidden);
    assert_eq!(book.merged_cells("Sales").unwrap(), [Area::new(0, 0, 0, 2), Area::new(10, 0, 12, 1)]);
    assert_eq!(r_text(&book, 10, 0), "tall");
    assert_eq!(r_text(&book, 11, 2), "beside");
    let r = book.range_with_formulas("Sales").unwrap();
    assert_eq!(r.get(0, 0), Value::Text("Quarterly sales"));
    assert_eq!(r.get(2, 0), Value::Text("North  west"));
    assert_eq!(r.formula(4, 1), Some("SUM(B3:B4)"));
    assert_eq!(r.get(4, 1), Value::Number(1250.5));
    assert_eq!(r.formula(4, 2), Some("IF(B5>1000,\"big\",\"small\")"));
    assert_eq!(r.get(4, 2), Value::Text("big"));
    assert_eq!(r.get(5, 2), Value::Error(CellError::Div0));
    assert_eq!(r.get(6, 0), Value::Text("line one\nline two\ttabbed"));
    assert_eq!(r.get(7, 0), Value::Date(excel::date::serial(2026, 12, 5)));
    assert_eq!(book.number_format(r.style(2, 1)), "\"R \"#,##0.00;\"-R \"#,##0.00");
    let names: Vec<_> = book.defined_names().iter().map(|n| (n.name.as_str(), n.formula.as_str())).collect();
    assert_eq!(names, [("Amounts", "Sales!$B$3:$B$4"), ("Total", "Sales!$B$5*2")]);
}

#[test]
#[ignore = "writes an .xlsx for Excel to save as .ods: set XLSX_OUT"]
fn write_xlsx_sample() {
    let path = std::env::var("XLSX_OUT").unwrap();
    rich_workbook().save(path).unwrap();
}

/// Assorted value types and number formats.
fn types_workbook() -> Writer {
    let mut w = Writer::new();
    let f = |w: &mut Writer, code: &str| w.add_format(Format::new().num_format(code));
    let (time, elapsed, stamp, sci, text, paren, pct, long_date) = (
        f(&mut w, "h:mm AM/PM"),
        f(&mut w, "[h]:mm"),
        f(&mut w, "yyyy-mm-dd hh:mm:ss"),
        f(&mut w, "0.00E+00"),
        f(&mut w, "@"),
        f(&mut w, "#,##0.00;(#,##0.00)"),
        f(&mut w, "0.00%"),
        f(&mut w, "dddd, d mmmm yyyy"),
    );
    let types = w.add_sheet("Types").unwrap();
    let other = w.add_sheet("Other").unwrap();
    w.sheet(other).write(0, 0, 5.0, None).unwrap();
    let s = w.sheet(types);
    s.write(0, 0, 0.5, Some(time)).unwrap();
    s.write(1, 0, 1.5, Some(elapsed)).unwrap();
    s.write(2, 0, excel::date::serial_time(2026, 3, 9, 14, 5, 30.0), Some(stamp)).unwrap();
    s.write(3, 0, true, None).unwrap().write(3, 1, false, None).unwrap();
    s.write(4, 0, 12345.678, Some(sci)).unwrap();
    s.write(5, 0, "007", Some(text)).unwrap();
    s.write(6, 0, -1234.5, Some(paren)).unwrap();
    s.write(7, 0, 0.255, Some(pct)).unwrap();
    s.write(8, 0, 1e20, None).unwrap();
    s.write(9, 0, "  é ü 日本 <&>", None).unwrap();
    s.formula(10, 0, "=Other!A1*2", None, 10.0).unwrap();
    s.formula(10, 1, "=\"a\"&\"b\"", None, "ab").unwrap();
    s.write(11, 0, excel::date::serial(2026, 3, 9), Some(long_date)).unwrap();
    s.write(12, 0, 0.1 + 0.2, None).unwrap();
    w
}

#[test]
#[ignore = "writes an .xlsx of assorted value types for Excel to save as .ods: set XLSX_OUT"]
fn write_xlsx_types() {
    types_workbook().save(std::env::var("XLSX_OUT").unwrap()).unwrap();
}

#[test]
#[ignore = "writes the same as an .ods for checking in Excel: set ODS_TYPES_OUT"]
fn write_ods_types() {
    types_workbook().save_as(std::env::var("ODS_TYPES_OUT").unwrap(), FileFormat::Ods).unwrap();
}

fn r_text(book: &Workbook, row: u32, col: u16) -> String {
    book.range("Sales").unwrap().get(row, col).to_text()
}

// ---------------------------------------------------------------------------------------------------
// Reading files made by Excel
// ---------------------------------------------------------------------------------------------------

#[test]
fn reads_an_excel_saved_ods() {
    let book = Workbook::open("tests/ods/excel-rich.ods").unwrap();
    assert_eq!(book.format(), FileFormat::Ods);
    assert_eq!(book.sheet_names(), ["Sales", "Notes_&_'old'_list"]);
    assert_eq!(book.sheets()[1].visibility, Visibility::Hidden);
    assert_eq!(book.merged_cells("Sales").unwrap(), [Area::new(0, 0, 0, 2)]);
    // The 1,048,566 empty rows and 16,384 empty columns Excel lists after the data are not cells.
    let range = book.range_with_formulas("Sales").unwrap();
    assert_eq!(range.area().unwrap().name(), "A1:C8");
    assert_eq!(range.get(0, 0), Value::Text("Quarterly sales"));
    assert_eq!(range.get(2, 0), Value::Text("North  west"));
    assert_eq!(range.get(2, 1), Value::Number(1500.5));
    assert_eq!(book.number_format(range.style(2, 1)), "\"R\" #,##0.00;-\"R\" #,##0.00");
    assert_eq!(book.number_format(range.style(2, 2)), "0%");
    assert_eq!(range.formula(4, 1), Some("SUM(B3:B4)"));
    assert_eq!(range.get(4, 1), Value::Number(1250.5));
    assert_eq!(range.formula(4, 2), Some("IF(B5>1000,\"big\",\"small\")"));
    assert_eq!(range.get(5, 2), Value::Error(CellError::Div0));
    assert_eq!(range.get(6, 0), Value::Text("line one\nline two\ttabbed"));
    assert_eq!(range.get(7, 0), Value::Date(excel::date::serial(2026, 12, 5)));
    assert_eq!(book.number_format(range.style(7, 0)), "dd mmm yyyy");
    // Without asking for formulas there are none.
    assert_eq!(book.range("Sales").unwrap().formula(4, 1), None);
    let names: Vec<_> = book.defined_names().iter().map(|n| (n.name.as_str(), n.formula.as_str())).collect();
    assert_eq!(names, [("Amounts", "Sales!$B$3:$B$4"), ("Total", "Sales!$B$5*2")]);
    // Streaming gives the same rows.
    let mut rows = book.rows("Sales").unwrap().with_formulas(true);
    let mut seen = 0;
    while let Some(row) = rows.next_row().unwrap() {
        seen += 1;
        if row.index == 4 {
            assert_eq!(row.cell(1).unwrap().formula, Some("SUM(B3:B4)"));
        }
    }
    assert_eq!(seen, 8);
}

#[test]
fn reads_assorted_types_from_excel() {
    let book = Workbook::open("tests/ods/excel-types.ods").unwrap();
    let r = book.range_with_formulas("Types").unwrap();
    assert_eq!(r.get(0, 0), Value::Date(0.5));
    assert_eq!(book.number_format(r.style(0, 0)), "h:mm AM/PM");
    assert_eq!(r.get(1, 0), Value::Date(1.5));
    assert_eq!(book.number_format(r.style(1, 0)), "[h]:mm");
    let stamp = excel::date::serial_time(2026, 3, 9, 14, 5, 30.0);
    match r.get(2, 0) {
        Value::Date(n) => assert!((n - stamp).abs() < 1e-9),
        other => panic!("{other:?}"),
    }
    assert_eq!(r.get(3, 0), Value::Bool(true));
    assert_eq!(r.get(3, 1), Value::Bool(false));
    assert_eq!(r.get(4, 0), Value::Number(12345.678));
    assert_eq!(book.number_format(r.style(4, 0)), "0.00E+00");
    assert_eq!(r.get(5, 0), Value::Text("007"));
    assert_eq!(book.number_format(r.style(5, 0)), "@");
    assert_eq!(book.number_format(r.style(6, 0)), "#,##0.00;(#,##0.00)");
    assert_eq!(book.number_format(r.style(7, 0)), "0.00%");
    assert_eq!(r.get(8, 0), Value::Number(1e20));
    assert_eq!(r.get(9, 0), Value::Text("  é ü 日本 <&>"));
    assert_eq!(r.formula(10, 0), Some("Other!A1*2"));
    assert_eq!(r.get(10, 0), Value::Number(10.0));
    assert_eq!(r.formula(10, 1), Some("\"a\"&\"b\""));
    assert_eq!(r.get(11, 0), Value::Date(excel::date::serial(2026, 3, 9)));
    assert_eq!(book.number_format(r.style(11, 0)), "dddd, d mmmm yyyy");
    assert_eq!(r.get(12, 0), Value::Number(0.1 + 0.2));
}

// ---------------------------------------------------------------------------------------------------
// Reading hand-made files, in the style LibreOffice writes
// ---------------------------------------------------------------------------------------------------

const NS: &str = r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/""#;

/// Styles and a sheet in the shape LibreOffice writes them. Made-up figures.
fn libre_document(body: &str) -> String {
    format!(
        r##"<?xml version="1.0" encoding="UTF-8"?>
<office:document {NS} office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet">
 <office:styles>
  <number:number-style style:name="N2"><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>
  <number:percentage-style style:name="N11"><number:number number:decimal-places="1" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style>
  <number:date-style style:name="N37"><number:day number:style="long"/><number:text>/</number:text><number:month number:style="long"/><number:text>/</number:text><number:year number:style="long"/></number:date-style>
  <number:time-style style:name="N46" number:truncate-on-overflow="false"><number:hours/><number:text>:</number:text><number:minutes number:style="long"/></number:time-style>
  <number:number-style style:name="N5P0"><number:number number:decimal-places="0" number:min-integer-digits="1"/></number:number-style>
  <number:number-style style:name="N5"><style:text-properties fo:color="#ff0000"/><number:text>-</number:text><number:number number:decimal-places="0" number:min-integer-digits="1"/><style:map style:condition="value()&gt;=0" style:apply-style-name="N5P0"/></number:number-style>
  <number:currency-style style:name="N105"><number:currency-symbol number:language="en" number:country="ZA">R</number:currency-symbol><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:currency-style>
  <style:style style:name="Default" style:family="table-cell"/>
  <style:style style:name="Money" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N2"/>
 </office:styles>
 <office:automatic-styles>
  <style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Money"/>
  <style:style style:name="ce2" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N11"/>
  <style:style style:name="ce3" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N37"/>
  <style:style style:name="ce4" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N46"/>
  <style:style style:name="ce5" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N5"/>
  <style:style style:name="ce6" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N105"/>
  <style:style style:name="ta1" style:family="table"><style:table-properties table:display="true"/></style:style>
  <style:style style:name="ta2" style:family="table"><style:table-properties table:display="false"/></style:style>
 </office:automatic-styles>
 <office:body><office:spreadsheet>
{body}
 </office:spreadsheet></office:body>
</office:document>"##
    )
}

const LEDGER: &str = r##"
  <table:table table:name="Ledger" table:style-name="ta1">
   <table:table-column table:style-name="co1" table:default-cell-style-name="ce1"/>
   <table:table-column table:style-name="co2" table:number-columns-repeated="1023"/>
   <table:table-row>
    <table:table-cell office:value-type="string" calcext:value-type="string"><text:p>Item</text:p></table:table-cell>
    <table:table-cell office:value-type="string"><text:p>Cost</text:p></table:table-cell>
    <table:table-cell office:value-type="string"><text:p>Share</text:p></table:table-cell>
    <table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="2" office:value-type="string"><text:p>Wide<text:s/>and<text:s text:c="3"/>tall</text:p></table:table-cell>
    <table:covered-table-cell/>
   </table:table-row>
   <table:table-row>
    <table:table-cell office:value-type="string"><text:p>Pen<text:line-break/>blue</text:p><text:p>second <text:span>par</text:span>agraph</text:p></table:table-cell>
    <table:table-cell table:style-name="ce1" office:value-type="float" office:value="1234.5"><text:p>1,234.50</text:p></table:table-cell>
    <table:table-cell table:style-name="ce2" office:value-type="percentage" office:value="0.255"><text:p>25.5%</text:p></table:table-cell>
    <table:covered-table-cell table:number-columns-repeated="2"/>
   </table:table-row>
   <table:table-row table:number-rows-repeated="3">
    <table:table-cell table:style-name="ce3" office:value-type="date" office:date-value="2026-11-01"><text:p>01/11/2026</text:p></table:table-cell>
    <table:table-cell table:style-name="ce4" office:value-type="time" office:time-value="PT30H15M00S"><text:p>30:15</text:p></table:table-cell>
    <table:table-cell office:value-type="boolean" office:boolean-value="true"><text:p>TRUE</text:p></table:table-cell>
    <table:table-cell office:value-type="date" office:date-value="2026-11-01T08:30:00.5"><text:p>x</text:p></table:table-cell>
   </table:table-row>
   <table:table-row>
    <table:table-cell table:number-columns-repeated="2"/>
    <table:table-cell table:style-name="ce5" office:value-type="float" office:value="-7"><text:p>-7</text:p></table:table-cell>
    <table:table-cell table:style-name="ce6" office:value-type="currency" office:currency="ZAR" office:value="19.99"><text:p>R19.99</text:p></table:table-cell>
    <table:table-cell office:value-type="string" office:string-value="from the attribute"><office:annotation><dc:creator>Someone</dc:creator><text:p>a note, not the value</text:p></office:annotation></table:table-cell>
   </table:table-row>
   <table:table-row>
    <table:table-cell table:formula="of:=SUM([.B3:.B5])*[Archive.A1]" office:value-type="float" office:value="12"><text:p>12</text:p></table:table-cell>
    <table:table-cell table:formula="of:=IF([.A1]=&quot;Item&quot;;&quot;yes&quot;;&quot;no&quot;)" office:value-type="string" office:string-value="yes"><text:p>yes</text:p></table:table-cell>
    <table:table-cell table:formula="of:=[.A1]/0" office:value-type="string" office:string-value="" calcext:value-type="error"><text:p>#DIV/0!</text:p></table:table-cell>
    <table:table-cell table:formula="msoxl:=1+1" office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell>
   </table:table-row>
   <table:table-row table:number-rows-repeated="1048560"><table:table-cell table:number-columns-repeated="1024"/></table:table-row>
  </table:table>
  <table:table table:name="Archive" table:style-name="ta2">
   <table:table-column table:number-columns-repeated="1024"/>
   <table:table-row><table:table-cell office:value-type="float" office:value="3"><text:p>3</text:p></table:table-cell></table:table-row>
  </table:table>
  <table:named-expressions>
   <table:named-range table:name="Costs" table:base-cell-address="$Ledger.$B$2" table:cell-range-address="$Ledger.$B$2:.$B$5"/>
   <table:named-expression table:name="Doubled" table:base-cell-address="$Ledger.$A$1" table:expression="of:=[$Ledger.$B$2]*2"/>
  </table:named-expressions>"##;

fn check_ledger(book: &Workbook) {
    assert_eq!(book.format(), FileFormat::Ods);
    assert_eq!(book.sheet_names(), ["Ledger", "Archive"]);
    assert_eq!(book.sheets()[0].visibility, Visibility::Visible);
    assert_eq!(book.sheets()[1].visibility, Visibility::Hidden);
    let r = book.range_with_formulas("Ledger").unwrap();
    assert_eq!(r.area().unwrap().name(), "A1:E7");
    assert_eq!(book.merged_cells("Ledger").unwrap(), [Area::new(0, 3, 1, 4)]);
    assert_eq!(r.get(0, 3), Value::Text("Wide and   tall"));
    assert_eq!(r.get(1, 0), Value::Text("Pen\nblue\nsecond paragraph"));
    // The cell style's number format comes through its parent style.
    assert_eq!(r.get(1, 1), Value::Number(1234.5));
    assert_eq!(book.number_format(r.style(1, 1)), "#,##0.00");
    assert_eq!(book.number_format(r.style(1, 2)), "0.0%");
    // Rows repeated three times.
    for row in 2..5 {
        assert_eq!(r.get(row, 0), Value::Date(excel::date::serial(2026, 11, 1)));
        assert_eq!(book.number_format(r.style(row, 0)), "dd/mm/yyyy");
        assert_eq!(r.get(row, 1), Value::Date(30.25 / 24.0));
        assert_eq!(book.number_format(r.style(row, 1)), "[h]:mm");
        assert_eq!(r.get(row, 2), Value::Bool(true));
    }
    match r.get(2, 3) {
        Value::Date(n) => assert!((n - (excel::date::serial(2026, 11, 1) + (8.5 * 3600.0 + 0.5) / 86_400.0)).abs() < 1e-9),
        other => panic!("{other:?}"),
    }
    assert_eq!(book.number_format(r.style(5, 2)), "0;-0");
    assert_eq!(r.get(5, 2), Value::Number(-7.0));
    assert_eq!(r.get(5, 3), Value::Number(19.99));
    assert_eq!(book.number_format(r.style(5, 3)), "\"R\"#,##0.00");
    // The note's text is not the value; the string-value attribute is.
    assert_eq!(r.get(5, 4), Value::Text("from the attribute"));
    assert_eq!(r.formula(6, 0), Some("SUM(B3:B5)*Archive!A1"));
    assert_eq!(r.get(6, 0), Value::Number(12.0));
    assert_eq!(r.formula(6, 1), Some("IF(A1=\"Item\",\"yes\",\"no\")"));
    assert_eq!(r.get(6, 2), Value::Error(CellError::Div0));
    assert_eq!(r.formula(6, 3), Some("1+1"));
    let archive = book.range("Archive").unwrap();
    assert_eq!((archive.height(), archive.width()), (1, 1));
    let names: Vec<_> = book.defined_names().iter().map(|n| (n.name.as_str(), n.formula.as_str(), n.sheet)).collect();
    assert_eq!(names, [("Costs", "Ledger!$B$2:$B$5", None), ("Doubled", "Ledger!$B$2*2", None)]);
}

#[test]
fn reads_a_flat_ods() {
    let xml = libre_document(LEDGER);
    check_ledger(&Workbook::from_bytes(xml.into_bytes()).unwrap());
}

/// A zip with the entries stored, the first being `mimetype`.
fn stored_zip(files: &[(&str, &[u8])]) -> Vec<u8> {
    fn crc(data: &[u8]) -> u32 {
        let mut c = !0u32;
        for &b in data {
            c ^= u32::from(b);
            for _ in 0..8 {
                c = if c & 1 != 0 { (c >> 1) ^ 0xEDB8_8320 } else { c >> 1 };
            }
        }
        !c
    }
    let (mut out, mut dir) = (Vec::new(), Vec::new());
    for (name, data) in files {
        let offset = out.len() as u32;
        let mut head = Vec::new();
        head.extend_from_slice(&[20, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
        head.extend_from_slice(&crc(data).to_le_bytes());
        head.extend_from_slice(&(data.len() as u32).to_le_bytes());
        head.extend_from_slice(&(data.len() as u32).to_le_bytes());
        head.extend_from_slice(&(name.len() as u16).to_le_bytes());
        head.extend_from_slice(&[0, 0]);
        out.extend_from_slice(b"PK\x03\x04");
        out.extend_from_slice(&head);
        out.extend_from_slice(name.as_bytes());
        out.extend_from_slice(data);
        dir.extend_from_slice(b"PK\x01\x02");
        dir.extend_from_slice(&[20, 0]);
        dir.extend_from_slice(&head);
        dir.extend_from_slice(&[0; 10]);
        dir.extend_from_slice(&offset.to_le_bytes());
        dir.extend_from_slice(name.as_bytes());
    }
    let at = out.len() as u32;
    out.extend_from_slice(&dir);
    out.extend_from_slice(b"PK\x05\x06\0\0\0\0");
    out.extend_from_slice(&(files.len() as u16).to_le_bytes());
    out.extend_from_slice(&(files.len() as u16).to_le_bytes());
    out.extend_from_slice(&(dir.len() as u32).to_le_bytes());
    out.extend_from_slice(&at.to_le_bytes());
    out.extend_from_slice(&[0, 0]);
    out
}

/// An `.ods` package whose styles are in `styles.xml` and whose sheets are in `content.xml`.
fn package(mimetype: &str, styles_and_body: (&str, &str)) -> Vec<u8> {
    let (styles, body) = styles_and_body;
    let styles = format!(r#"<?xml version="1.0"?><office:document-styles {NS} office:version="1.3">{styles}</office:document-styles>"#);
    let content = format!(
        r#"<?xml version="1.0"?><office:document-content {NS} office:version="1.3"><office:body><office:spreadsheet>{body}</office:spreadsheet></office:body></office:document-content>"#
    );
    stored_zip(&[("mimetype", mimetype.as_bytes()), ("styles.xml", styles.as_bytes()), ("content.xml", content.as_bytes())])
}

#[test]
fn reads_an_ods_package_with_styles_in_a_separate_part() {
    // The same document as the flat one, split the way a package splits it.
    let flat = libre_document(LEDGER);
    let styles_start = flat.find("<office:styles>").unwrap();
    let styles_end = flat.find("</office:automatic-styles>").unwrap() + "</office:automatic-styles>".len();
    let (named, auto) = flat[styles_start..styles_end].split_once("<office:automatic-styles>").unwrap();
    let named = named.to_string();
    let content = format!(
        r#"<?xml version="1.0"?><office:document-content {NS} office:version="1.3"><office:automatic-styles>{}<office:body><office:spreadsheet>{LEDGER}</office:spreadsheet></office:body></office:document-content>"#,
        auto
    );
    let styles = format!(r#"<?xml version="1.0"?><office:document-styles {NS} office:version="1.3">{named}</office:document-styles>"#);
    let bytes = stored_zip(&[
        ("mimetype", b"application/vnd.oasis.opendocument.spreadsheet"),
        ("styles.xml", styles.as_bytes()),
        ("content.xml", content.as_bytes()),
    ]);
    check_ledger(&Workbook::from_bytes(bytes).unwrap());
}

#[test]
fn other_opendocument_files_say_what_they_are() {
    let bytes = package("application/vnd.oasis.opendocument.text", ("", ""));
    let err = Workbook::from_bytes(bytes).err().unwrap();
    assert!(matches!(err, Error::Unsupported(_)), "{err:?}");
    assert!(err.to_string().contains("not a spreadsheet"), "{err}");
    // A package with no content.
    let bytes = stored_zip(&[("mimetype", b"application/vnd.oasis.opendocument.spreadsheet")]);
    assert!(matches!(Workbook::from_bytes(bytes).err().unwrap(), Error::MissingPart(_)));
    // A spreadsheet with no sheets.
    let bytes = package("application/vnd.oasis.opendocument.spreadsheet", ("", ""));
    assert!(matches!(Workbook::from_bytes(bytes).err().unwrap(), Error::Unsupported(_)));
}

#[test]
fn a_1904_workbook_reads_its_dates_on_that_system() {
    let body = r##"<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>
      <table:table table:name="T"><table:table-row><table:table-cell office:value-type="date" office:date-value="1904-01-02"><text:p>x</text:p></table:table-cell></table:table-row></table:table>"##;
    let book = Workbook::from_bytes(libre_document(body).into_bytes()).unwrap();
    assert!(book.is_1904());
    assert_eq!(book.range("T").unwrap().get(0, 0), Value::Date(1.0));
}

#[test]
fn excel_style_value_types_and_odd_spacing() {
    let body = r##"<table:table table:name="T"><table:table-row>
        <table:table-cell office:value-type="error" office:string-value="#N/A"><text:p>#N/A</text:p></table:table-cell>
        <table:table-cell office:value-type="string">
           <text:p>  lots   of
               space  </text:p></table:table-cell>
        <table:table-cell office:value-type="float" office:value="not a number"/>
        <table:table-cell office:value-type="string"><text:p/></table:table-cell>
        <table:table-cell office:value-type="float" office:value="3"/>
      </table:table-row></table:table>"##;
    let book = Workbook::from_bytes(libre_document(body).into_bytes()).unwrap();
    let r = book.range("T").unwrap();
    assert_eq!(r.get(0, 0), Value::Error(CellError::NotAvailable));
    assert_eq!(r.get(0, 1), Value::Text("lots of space "));
    assert_eq!(r.get(0, 2), Value::Empty);
    assert_eq!(r.get(0, 3), Value::Empty);
    assert_eq!(r.get(0, 4), Value::Number(3.0));
}

// ---------------------------------------------------------------------------------------------------
// Crafted files
// ---------------------------------------------------------------------------------------------------

#[test]
fn repeats_are_bounded() {
    // Every one of 16,384 columns on every one of a million rows: far more cells than the file is worth.
    let body = r#"<table:table table:name="T"><table:table-row table:number-rows-repeated="1048576"><table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="16384"/></table:table-row></table:table>"#;
    let err = Workbook::from_bytes(libre_document(body).into_bytes()).err().unwrap();
    assert!(matches!(err, Error::Unsupported(_)), "{err:?}");
    assert!(err.to_string().contains("repeats cells too many times"), "{err}");

    // A cell repeated past the last column stops at the last column.
    let body = r#"<table:table table:name="T"><table:table-row><table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="4000000000"/></table:table-row></table:table>"#;
    let book = Workbook::from_bytes(libre_document(body).into_bytes()).unwrap();
    assert_eq!(book.range("T").unwrap().width(), 16384);

    // A row repeated a million times is a million rows to hold.
    let body = r#"<table:table table:name="T"><table:table-row table:number-rows-repeated="4000000000"><table:table-cell office:value-type="float" office:value="1"/></table:table-row></table:table>"#;
    let err = Workbook::from_bytes(libre_document(body).into_bytes()).err().unwrap();
    assert!(matches!(err, Error::Unsupported(_)), "{err:?}");

    // Empty cells and rows, however often repeated, cost nothing.
    let body = r#"<table:table table:name="T"><table:table-row table:number-rows-repeated="4000000000"><table:table-cell table:number-columns-repeated="4000000000"/></table:table-row><table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row></table:table>"#;
    let book = Workbook::from_bytes(libre_document(body).into_bytes()).unwrap();
    assert_eq!(book.range("T").unwrap().area(), None);
    let body = r#"<table:table table:name="T"><table:table-row table:number-rows-repeated="10"><table:table-cell table:number-columns-repeated="5"/></table:table-row><table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row></table:table>"#;
    let book = Workbook::from_bytes(libre_document(body).into_bytes()).unwrap();
    assert_eq!(book.range("T").unwrap().area().unwrap().name(), "A11");
    // A merge, a span or a repeat past the sheet's edge is clipped, not trusted.
    let body = r#"<table:table table:name="T"><table:table-row><table:table-cell table:number-columns-spanned="4000000000" table:number-rows-spanned="4000000000" office:value-type="string"><text:p>x</text:p></table:table-cell></table:table-row></table:table>"#;
    let book = Workbook::from_bytes(libre_document(body).into_bytes()).unwrap();
    assert_eq!(book.merged_cells("T").unwrap(), [Area::new(0, 0, 1_048_575, 16383)]);
}

#[test]
fn huge_text_is_refused() {
    let body = r#"<table:table table:name="T"><table:table-row><table:table-cell office:value-type="string"><text:p>a<text:s text:c="4000000000"/></text:p></table:table-cell></table:table-row></table:table>"#;
    let err = Workbook::from_bytes(libre_document(body).into_bytes()).err().unwrap();
    assert!(matches!(err, Error::Unsupported(_)), "{err:?}");
}

#[test]
fn damaged_files_are_errors_not_panics() {
    for body in [
        "<table:table table:name=\"T\"><table:table-row><table:table-cell office:value-type=\"string\"><text:p>cut off",
        "<table:table><table:table-cell/></table:table>",
        "<table:table table:name=\"T\"><table:table-row><table:table-cell table:style-name=\"missing\" office:value-type=\"date\" office:date-value=\"garbage\"/></table:table-row></table:table>",
        "<table:table table:name=\"T\"><table:table-row><table:table-cell office:value-type=\"time\" office:time-value=\"PT\"/></table:table-row></table:table>",
    ] {
        let _ = Workbook::from_bytes(libre_document(body).into_bytes());
    }
}

// ---------------------------------------------------------------------------------------------------
// Writing
// ---------------------------------------------------------------------------------------------------

#[test]
fn the_package_starts_with_a_stored_mimetype() {
    let bytes = Writer::new().to_bytes_as(FileFormat::Ods).unwrap();
    assert_eq!(&bytes[..4], b"PK\x03\x04");
    assert_eq!(&bytes[8..10], [0, 0], "stored, not compressed");
    assert_eq!(&bytes[30..38], b"mimetype");
    assert_eq!(&bytes[38..38 + 46], b"application/vnd.oasis.opendocument.spreadsheet");
    // An empty workbook still has a sheet, as it does for .xlsx.
    assert_eq!(Workbook::from_bytes(bytes).unwrap().sheet_names(), ["Sheet1"]);
    assert_eq!(FileFormat::Ods.extension(), "ods");
}

#[test]
fn a_workbook_is_written_once() {
    let mut w = Writer::new();
    w.add_sheet("A").unwrap();
    w.to_bytes_as(FileFormat::Ods).unwrap();
    assert!(matches!(w.to_bytes_as(FileFormat::Ods), Err(Error::Unsupported(_))));
    assert!(matches!(w.to_bytes(), Err(Error::Unsupported(_))));
}

#[test]
fn what_an_ods_cannot_hold_is_refused_by_name() {
    use excel::write::{DataValidation, Hyperlink, Note, Rule, Table, TableColumn};
    type Build = fn(&mut Writer);
    let cases: [(&str, Build); 8] = [
        ("a table", |w| {
            let id = w.add_sheet("S").unwrap();
            w.sheet(id).add_table(Table::new("T", Area::new(0, 0, 1, 0), vec![TableColumn::new("A")])).unwrap();
        }),
        ("conditional formatting", |w| {
            let id = w.add_sheet("S").unwrap();
            w.sheet(id).conditional_format(&[Area::new(0, 0, 3, 0)], Rule::Expression("=A1>1".into()), Format::new().bold());
        }),
        ("data validation", |w| {
            let id = w.add_sheet("S").unwrap();
            w.sheet(id).data_validation(DataValidation::list_of(Area::new(0, 0, 3, 0), &["a", "b"]));
        }),
        ("a hyperlink", |w| {
            let id = w.add_sheet("S").unwrap();
            w.sheet(id).hyperlink(0, 0, Hyperlink::url("https://example.com"), None).unwrap();
        }),
        ("a note", |w| {
            let id = w.add_sheet("S").unwrap();
            w.sheet(id).note(0, 0, Note::new("hi")).unwrap();
        }),
        ("an auto filter", |w| {
            let id = w.add_sheet("S").unwrap();
            w.sheet(id).autofilter(Area::new(0, 0, 3, 1));
        }),
        ("rich text", |w| {
            let id = w.add_sheet("S").unwrap();
            w.sheet(id).write_rich(0, 0, &[("a", None), ("b", Some(&Format::new().bold()))], None).unwrap();
        }),
        ("a dynamic array formula", |w| {
            let id = w.add_sheet("S").unwrap();
            w.sheet(id).dynamic_formula(0, 0, "=SEQUENCE(3)", None).unwrap();
        }),
    ];
    for (what, build) in cases {
        let mut w = Writer::new();
        build(&mut w);
        let err = w.to_bytes_as(FileFormat::Ods).err().unwrap_or_else(|| panic!("{what} was written"));
        assert!(matches!(err, Error::Unsupported(_)), "{what}: {err:?}");
        assert!(err.to_string().contains(what), "{what}: {err}");
        // The refusal does not use the workbook up.
        assert!(w.to_bytes().is_ok(), "{what}");
    }
    // Formats and formulas with no ODS spelling.
    let mut w = Writer::new();
    let fraction = w.add_format(Format::new().num_format("# ?/?"));
    let id = w.add_sheet("S").unwrap();
    w.sheet(id).write(0, 0, 0.5, Some(fraction)).unwrap();
    assert!(matches!(w.to_bytes_as(FileFormat::Ods), Err(Error::Unsupported(_))));
    let mut w = Writer::new();
    let fill = w.add_format(Format::new().align(Align::Fill));
    let id = w.add_sheet("S").unwrap();
    w.sheet(id).write(0, 0, "x", Some(fill)).unwrap();
    assert!(matches!(w.to_bytes_as(FileFormat::Ods), Err(Error::Unsupported(_))));
    let mut w = Writer::new();
    let id = w.add_sheet("S").unwrap();
    w.sheet(id).formula(0, 0, "=Sales[Total]", None, 1.0).unwrap();
    assert!(matches!(w.to_bytes_as(FileFormat::Ods), Err(Error::Unsupported(_))));
    let mut w = Writer::new();
    let id = w.add_sheet("S").unwrap();
    w.sheet(id).write(0, 0, "bell\u{7}", None).unwrap();
    assert!(matches!(w.to_bytes_as(FileFormat::Ods), Err(Error::Unsupported(_))));
    let mut w = Writer::new();
    let id = w.add_sheet("S").unwrap();
    w.define_sheet_name(id, "Local", "S!$A$1");
    assert!(matches!(w.to_bytes_as(FileFormat::Ods), Err(Error::Unsupported(_))));
}

#[test]
fn merges_gaps_and_covered_cells_round_trip() {
    let mut w = Writer::new();
    let id = w.add_sheet("S").unwrap();
    let s = w.sheet(id);
    s.write(3, 2, "top left", None).unwrap();
    s.write(4, 3, "hidden under the merge", None).unwrap();
    s.write(4, 5, "right of it", None).unwrap();
    s.write(100, 0, "far down", None).unwrap();
    s.merge(Area::new(3, 2, 5, 3));
    s.merge(Area::new(7, 0, 7, 1)); // no cell of its own
    let book = round_trip(&mut w);
    assert_eq!(book.merged_cells("S").unwrap(), [Area::new(3, 2, 5, 3), Area::new(7, 0, 7, 1)]);
    let r = book.range("S").unwrap();
    assert_eq!(r.get(3, 2), Value::Text("top left"));
    // A merged area holds one value: the others are covered.
    assert_eq!(r.get(4, 3), Value::Empty);
    assert_eq!(r.get(4, 5), Value::Text("right of it"));
    assert_eq!(r.get(100, 0), Value::Text("far down"));
}

#[test]
fn text_with_awkward_spacing_round_trips() {
    let samples = [" leading", "trailing ", "  two  spaces  ", "a b", "tab\there", "a\nb\n\nc", "<&>\"'", "日本語 é", "x  "];
    let mut w = Writer::new();
    let id = w.add_sheet("S").unwrap();
    for (i, t) in samples.iter().enumerate() {
        w.sheet(id).write(i as u32, 0, *t, None).unwrap();
    }
    let book = round_trip(&mut w);
    let r = book.range("S").unwrap();
    for (i, t) in samples.iter().enumerate() {
        assert_eq!(r.get(i as u32, 0), Value::Text(t), "{t:?}");
    }
}
