//! "XML Spreadsheet 2003" files, the plain-XML format bank and accounting exports still write with an
//! `.xls` name. Made-up data only.

use excel::{CellError, Editor, Value, Visibility, Workbook};

const BOOK: &str = r##"<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:html="http://www.w3.org/TR/REC-html40">
 <Styles>
  <Style ss:ID="Default" ss:Name="Normal"><Alignment ss:Vertical="Bottom"/></Style>
  <Style ss:ID="sDate"><NumberFormat ss:Format="Short Date"/></Style>
  <Style ss:ID="sMoney"><NumberFormat ss:Format="#,##0.00"/></Style>
 </Styles>
 <Worksheet ss:Name="Statement">
  <Table ss:ExpandedColumnCount="6" ss:ExpandedRowCount="10" x:FullColumns="1" x:FullRows="1">
   <Column ss:Width="80"/>
   <Row>
    <Cell ss:MergeAcross="2"><Data ss:Type="String">Bank &amp; Co statement</Data></Cell>
    <Cell><Data ss:Type="String">Page 1</Data></Cell>
   </Row>
   <Row ss:Index="3">
    <Cell><Data ss:Type="String">Date</Data></Cell>
    <Cell><Data ss:Type="String">Description</Data></Cell>
    <Cell><Data ss:Type="String">Amount</Data></Cell>
   </Row>
   <Row>
    <Cell ss:StyleID="sDate"><Data ss:Type="DateTime">2026-11-01T00:00:00.000</Data></Cell>
    <Cell><ss:Data ss:Type="String" xmlns="http://www.w3.org/TR/REC-html40"><B>Fee</B> for&#10;November</ss:Data></Cell>
    <Cell ss:StyleID="sMoney"><Data ss:Type="Number">-1234.5</Data></Cell>
    <Cell ss:Index="6"><Data ss:Type="Boolean">1</Data></Cell>
   </Row>
   <Row>
    <Cell ss:StyleID="sDate"/>
    <Cell ss:MergeDown="1"><Data ss:Type="String">Two rows</Data></Cell>
    <Cell><Data ss:Type="Error">#N/A</Data></Cell>
    <Cell ss:Formula="=R[-1]C*2"><Data ss:Type="Number">-2469</Data></Cell>
   </Row>
  </Table>
 </Worksheet>
 <Worksheet ss:Name="Hidden one">
  <Table><Row><Cell><Data ss:Type="Number">7</Data></Cell></Row></Table>
  <WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel"><Visible>SheetHidden</Visible></WorksheetOptions>
 </Worksheet>
</Workbook>
"##;

#[test]
fn reads_values_dates_merges_and_hidden_sheets() {
    let book = Workbook::from_bytes(BOOK.as_bytes().to_vec()).unwrap();
    assert!(book.is_xls());
    assert_eq!(book.sheet_names(), ["Statement", "Hidden one"]);
    assert_eq!(book.sheets()[1].visibility, Visibility::Hidden);
    let r = book.range("Statement").unwrap();
    assert_eq!(r.get(0, 0), Value::Text("Bank & Co statement"));
    assert_eq!(r.get(0, 3), Value::Text("Page 1"), "the column after a merge across");
    assert_eq!(r.get(1, 0), Value::Empty, "row 2 is skipped by ss:Index");
    assert_eq!(r.get(2, 2), Value::Text("Amount"));
    assert_eq!(r.get(3, 0), Value::Date(excel::date::serial(2026, 11, 1)));
    assert_eq!(r.get(3, 1), Value::Text("Fee for\nNovember"), "rich text joined, escapes decoded");
    assert_eq!(r.get(3, 2), Value::Number(-1234.5));
    assert_eq!(book.number_format(r.style(3, 2)), "#,##0.00");
    assert_eq!(r.get(3, 5), Value::Bool(true), "ss:Index jumps to column F");
    assert_eq!(r.get(4, 0), Value::Empty, "a styled cell with no data");
    assert_eq!(r.get(4, 2), Value::Error(CellError::NotAvailable));
    assert_eq!(r.get(4, 3), Value::Number(-2469.0), "a formula's cached result");
    let merged: Vec<String> = book.merged_cells("Statement").unwrap().iter().map(|a| a.name()).collect();
    assert_eq!(merged, ["A1:C1", "B5:B6"]);
    assert_eq!(book.range("Hidden one").unwrap().get(0, 0), Value::Number(7.0));

    // Streaming gives the same rows.
    let mut rows = book.rows("Statement").unwrap();
    let mut seen = Vec::new();
    while let Some(row) = rows.next_row().unwrap() {
        seen.push((row.index, row.cells().count()));
    }
    assert_eq!(seen, [(0, 2), (2, 3), (3, 4), (4, 3)]);
}

#[test]
fn a_byte_order_mark_and_leading_space_are_fine() {
    let with_bom = [b"\xEF\xBB\xBF\r\n  ".to_vec(), BOOK.as_bytes().to_vec()].concat();
    assert_eq!(Workbook::from_bytes(with_bom).unwrap().sheet_names().len(), 2);
}

#[test]
fn the_editor_refuses_it_plainly() {
    assert!(Editor::from_bytes(BOOK.as_bytes().to_vec()).is_err());
}

#[test]
fn other_xml_and_text_get_a_clear_error() {
    // CSV and tab-separated text are read as CSV now (see tests/csv.rs); HTML is still refused.
    let html = b"<html><table><tr><td>Name</td><td>Amount</td></tr>\n<tr><td>Acme</td><td>12.5</td></tr></table></html>";
    let err = Workbook::from_bytes(html.to_vec()).err().unwrap();
    assert!(err.to_string().contains("plain text"), "{err}");
    let err = Workbook::from_bytes(b"No delimiter here\nor here either\n".to_vec()).err().unwrap();
    assert!(err.to_string().contains("plain text"), "{err}");
    // XML that isn't a spreadsheet is still just "not a workbook".
    assert!(Workbook::from_bytes(b"<?xml version=\"1.0\"?><html/>".to_vec()).is_err());
    // A worksheet-less spreadsheet file is an error, not an empty workbook.
    let empty = r#"<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"></Workbook>"#;
    assert!(Workbook::from_bytes(empty.as_bytes().to_vec()).is_err());
}

#[test]
fn damaged_files_are_errors_not_panics() {
    for cut in [10, 100, 400, 800, 1200, 1600, BOOK.len() - 20] {
        let _ = Workbook::from_bytes(BOOK.as_bytes()[..cut].to_vec()).map(|b| {
            for n in b.sheet_names() {
                let _ = b.range(n).map(|r| r.cells().count());
            }
        });
    }
    let huge = BOOK.replace("ss:Index=\"6\"", "ss:Index=\"99999999\"").replace("<Row ss:Index=\"3\">", "<Row ss:Index=\"4294967295\">");
    let book = Workbook::from_bytes(huge.into_bytes()).unwrap();
    let _ = book.range("Statement").map(|r| r.cells().count());
}
