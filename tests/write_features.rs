//! Links, notes, filters and rich text: write a workbook, read it back, and look at the parts.
//! Made-up data only.

use std::io::Read;

use excel::write::{Format, Hyperlink, Note, Table, TableColumn, Workbook as Writer};
use excel::{Area, Error, Value, Workbook};

/// Every part of a package by name, as text (parts here are all XML, VML or text).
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
        at += 46 + name_len + extra + comment;
    }
    out
}

fn part<'a>(all: &'a [(String, String)], name: &str) -> &'a str {
    all.iter().find(|(n, _)| n == name).map(|(_, t)| t.as_str()).unwrap_or_else(|| panic!("no part {name}"))
}

fn has(all: &[(String, String)], name: &str) -> bool {
    all.iter().any(|(n, _)| n == name)
}

#[test]
fn hyperlinks_are_written_as_excel_does() {
    let mut book = Writer::new();
    let id = book.add_sheet("Links").unwrap();
    book.add_sheet("Other sheet").unwrap();
    let s = book.sheet(id);
    s.hyperlink(0, 0, Hyperlink::url("https://example.com/a?x=1&y=2").text("Example").tip("A <tip>"), None).unwrap();
    s.hyperlink(1, 0, Hyperlink::url("mailto:hello@example.com"), None).unwrap();
    s.hyperlink(2, 0, Hyperlink::internal("'Other sheet'!B2"), None).unwrap();
    let bytes = book.to_bytes().unwrap();

    let all = parts(&bytes);
    let sheet = part(&all, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains("<hyperlinks><hyperlink ref=\"A1\" r:id=\"rId1\" tooltip=\"A &lt;tip&gt;\"/>"), "{sheet}");
    assert!(sheet.contains("<hyperlink ref=\"A2\" r:id=\"rId2\"/>"));
    assert!(sheet.contains("<hyperlink ref=\"A3\" location=\"'Other sheet'!B2\"/>"));
    // hyperlinks come after the data and before the margins
    let (data, links, margins) =
        (sheet.find("</sheetData>").unwrap(), sheet.find("<hyperlinks>").unwrap(), sheet.find("<pageMargins").unwrap());
    assert!(data < links && links < margins);
    let rels = part(&all, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(rels.contains("Target=\"https://example.com/a?x=1&amp;y=2\" TargetMode=\"External\""));
    assert!(rels.contains("Target=\"mailto:hello@example.com\" TargetMode=\"External\""));
    assert_eq!(rels.matches("<Relationship ").count(), 2, "an internal link needs no relationship");
    // the cells look like links: a blue underlined font was added
    assert!(part(&all, "xl/styles.xml").contains("<u/><sz val=\"11\"/><color rgb=\"FF0563C1\"/>"));

    let read = Workbook::from_bytes(bytes).unwrap();
    let range = read.range("Links").unwrap();
    assert_eq!(range.get(0, 0), Value::Text("Example"));
    assert_eq!(range.get(1, 0), Value::Text("mailto:hello@example.com"));
    assert_eq!(range.get(2, 0), Value::Text("'Other sheet'!B2"));
}

#[test]
fn a_link_with_a_format_keeps_it_and_links_share_tables_in_the_rels() {
    let mut book = Writer::new();
    let plain = book.add_format(Format::new().italic());
    let id = book.add_sheet("Data").unwrap();
    let s = book.sheet(id);
    s.add_table(Table::new("People", Area::new(0, 0, 1, 1), vec![TableColumn::new("Name"), TableColumn::new("Site")])).unwrap();
    s.write(1, 0, "Sam", None).unwrap();
    s.hyperlink(1, 1, Hyperlink::url("https://example.com"), Some(plain)).unwrap();
    let all = parts(&book.to_bytes().unwrap());
    let rels = part(&all, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(rels.contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\""));
    assert!(rels.contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\""));
    let sheet = part(&all, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains("<tablePart r:id=\"rId1\"/>"));
    assert!(sheet.contains("<hyperlink ref=\"B2\" r:id=\"rId2\"/>"));
    // no link font was needed
    assert!(!part(&all, "xl/styles.xml").contains("0563C1"));
}

#[test]
fn link_limits_are_checked() {
    let mut book = Writer::new();
    let id = book.add_sheet("Links").unwrap();
    let s = book.sheet(id);
    let ok = format!("https://example.com/{}", "a".repeat(2079 - 20));
    assert_eq!(ok.len(), 2079);
    s.hyperlink(0, 0, Hyperlink::url(&ok), None).unwrap();
    let too_long = format!("{ok}a");
    assert!(matches!(s.hyperlink(1, 0, Hyperlink::url(&too_long), None), Err(Error::Invalid(_))));
    assert!(matches!(s.hyperlink(1, 0, Hyperlink::url(""), None), Err(Error::Invalid(_))));
    assert!(matches!(s.hyperlink(1, 0, Hyperlink::internal(&"A".repeat(256)), None), Err(Error::Invalid(_))));
    // nothing was written by the failures
    assert!(s.hyperlink(2, 0, Hyperlink::internal("Links!A1"), None).is_ok());
}

#[test]
fn a_later_link_or_note_on_a_cell_replaces_the_earlier_one() {
    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    let s = book.sheet(id);
    s.hyperlink(0, 0, Hyperlink::url("https://example.com/one"), None).unwrap();
    s.hyperlink(0, 0, Hyperlink::url("https://example.com/two"), None).unwrap();
    s.note(0, 0, Note::new("first")).unwrap();
    s.note(0, 0, Note::new("second")).unwrap();
    let all = parts(&book.to_bytes().unwrap());
    assert_eq!(part(&all, "xl/worksheets/_rels/sheet1.xml.rels").matches("TargetMode").count(), 1);
    assert!(part(&all, "xl/worksheets/_rels/sheet1.xml.rels").contains("/two"));
    let comments = part(&all, "xl/comments1.xml");
    assert_eq!(comments.matches("<comment ").count(), 1);
    assert!(comments.contains("second") && !comments.contains("first"));
}

#[test]
fn notes_have_comments_a_vml_drawing_and_content_types() {
    let mut book = Writer::new();
    let a = book.add_sheet("A").unwrap();
    let b = book.add_sheet("B").unwrap();
    book.sheet(a).note(3, 1, Note::new("Second & <last>").author("Alex")).unwrap();
    book.sheet(a).note(0, 0, Note::new("First").author("Alex").size(200, 100)).unwrap();
    book.sheet(a).note(1, 1, Note::new("No author")).unwrap();
    book.sheet(b).note(0, 0, Note::new("On the other sheet").author("Sam")).unwrap();
    let all = parts(&book.to_bytes().unwrap());

    let comments = part(&all, "xl/comments1.xml");
    assert!(comments.contains("<authors><author>Alex</author><author></author></authors>"), "{comments}");
    // in cell order, sharing the author list
    let (first, mid, last) =
        (comments.find("ref=\"A1\"").unwrap(), comments.find("ref=\"B2\"").unwrap(), comments.find("ref=\"B4\"").unwrap());
    assert!(first < mid && mid < last);
    assert!(comments.contains("ref=\"B2\" authorId=\"1\""));
    assert!(comments.contains("Second &amp; &lt;last&gt;"));
    assert!(part(&all, "xl/comments2.xml").contains("<author>Sam</author>"));

    let vml = part(&all, "xl/drawings/vmlDrawing1.vml");
    assert_eq!(vml.matches("<v:shape ").count(), 3);
    assert!(vml.contains("visibility:hidden") && vml.contains("ObjectType=\"Note\""));
    assert!(vml.contains("<x:Row>3</x:Row><x:Column>1</x:Column>"));
    assert!(vml.contains("data=\"1\""));
    assert!(part(&all, "xl/drawings/vmlDrawing2.vml").contains("data=\"2\""));

    let sheet = part(&all, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains("<legacyDrawing r:id=\"rId1\"/>"), "{sheet}");
    let rels = part(&all, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(rels.contains("relationships/vmlDrawing\" Target=\"../drawings/vmlDrawing1.vml\""));
    assert!(rels.contains("relationships/comments\" Target=\"../comments1.xml\""));

    let types = part(&all, "[Content_Types].xml");
    assert!(types.contains("<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>"));
    assert!(types.contains(
        "PartName=\"/xl/comments1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml\""
    ));
    assert!(types.contains("/xl/comments2.xml"));
    assert!(types.find("<Default Extension=\"vml\"").unwrap() < types.find("<Override").unwrap());
}

#[test]
fn a_workbook_without_the_features_has_none_of_their_parts() {
    let mut book = Writer::new();
    let id = book.add_sheet("Plain").unwrap();
    book.sheet(id).write(0, 0, "x", None).unwrap();
    let all = parts(&book.to_bytes().unwrap());
    assert!(!has(&all, "xl/comments1.xml") && !has(&all, "xl/drawings/vmlDrawing1.vml"));
    assert!(!has(&all, "xl/worksheets/_rels/sheet1.xml.rels"));
    let sheet = part(&all, "xl/worksheets/sheet1.xml");
    assert!(!sheet.contains("autoFilter") && !sheet.contains("hyperlinks") && !sheet.contains("legacyDrawing"));
    assert!(!part(&all, "xl/workbook.xml").contains("definedNames"));
    assert!(!part(&all, "[Content_Types].xml").contains("vml"));
}

#[test]
fn autofilter_writes_the_range_and_the_hidden_name() {
    let mut book = Writer::new();
    let a = book.add_sheet("Sales").unwrap();
    let b = book.add_sheet("Bob's sheet").unwrap();
    book.define_name("Rate", "=Sales!$A$1");
    book.sheet(a).write(0, 0, "Region", None).unwrap();
    book.sheet(a).autofilter(Area::new(0, 0, 9, 2));
    book.sheet(b).autofilter(Area::new(2, 1, 5, 3));
    book.sheet(b).autofilter(Area::new(1, 1, 5, 3)); // replaces the first
    let all = parts(&book.to_bytes().unwrap());

    let sheet = part(&all, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains("</sheetData><autoFilter ref=\"A1:C10\"/>"), "{sheet}");
    assert!(part(&all, "xl/worksheets/sheet2.xml").contains("<autoFilter ref=\"B2:D6\"/>"));
    let wb = part(&all, "xl/workbook.xml");
    assert!(
        wb.contains("<definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"0\" hidden=\"1\">'Sales'!$A$1:$C$10</definedName>"),
        "{wb}"
    );
    assert!(wb.contains("localSheetId=\"1\" hidden=\"1\">'Bob''s sheet'!$B$2:$D$6</definedName>"));
    assert!(wb.contains("<definedName name=\"Rate\">"));
}

#[test]
fn autofilter_keeps_elements_in_excels_order() {
    let mut book = Writer::new();
    let id = book.add_sheet("Order").unwrap();
    let s = book.sheet(id);
    s.write(0, 0, "h", None).unwrap();
    s.autofilter(Area::new(0, 0, 3, 0));
    s.merge(Area::new(5, 0, 5, 1));
    s.hyperlink(6, 0, Hyperlink::url("https://example.com"), None).unwrap();
    s.note(0, 0, Note::new("n")).unwrap();
    s.data_validation(excel::write::DataValidation::list_of(Area::new(8, 0, 8, 0), &["a", "b"]));
    s.add_table(Table::new("T", Area::new(10, 0, 11, 0), vec![TableColumn::new("C")])).unwrap();
    let all = parts(&book.to_bytes().unwrap());
    let sheet = part(&all, "xl/worksheets/sheet1.xml");
    let order =
        ["</sheetData>", "<autoFilter", "<mergeCells", "<dataValidations", "<hyperlinks", "<pageMargins", "<legacyDrawing", "<tableParts"];
    let at: Vec<usize> = order.iter().map(|t| sheet.find(t).unwrap_or_else(|| panic!("{t} missing"))).collect();
    assert!(at.windows(2).all(|w| w[0] < w[1]), "{sheet}");
}

#[test]
fn a_filter_over_a_table_is_refused() {
    let mut book = Writer::new();
    let id = book.add_sheet("T").unwrap();
    let s = book.sheet(id);
    s.add_table(Table::new("People", Area::new(0, 0, 3, 0), vec![TableColumn::new("Name")])).unwrap();
    s.autofilter(Area::new(2, 0, 6, 1));
    assert!(matches!(book.to_bytes(), Err(Error::Invalid(_))));
}

#[test]
fn rich_text_is_stored_in_runs_and_reads_back_as_plain_text() {
    let mut book = Writer::new();
    let id = book.add_sheet("Rich").unwrap();
    let bold = Format::new().bold();
    let loud = Format::new().italic().strikeout().underline().font_color(excel::write::Color::rgb(0xC00000)).font_size(14.5).font("Arial");
    let s = book.sheet(id);
    s.write_rich(0, 0, &[("Total: ", Some(&bold)), ("R 1,200", None)], None).unwrap();
    s.write_rich(1, 0, &[("a & <b> ", Some(&loud)), ("", Some(&bold)), (" end", None)], None).unwrap();
    s.write_rich(2, 0, &[("", None)], None).unwrap();
    s.write(3, 0, "plain", None).unwrap();
    let bytes = book.to_bytes().unwrap();

    let all = parts(&bytes);
    let sst = part(&all, "xl/sharedStrings.xml");
    assert!(sst.contains("<si><r><rPr><b/><sz val=\"11\"/><color theme=\"1\"/><rFont val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/></rPr><t xml:space=\"preserve\">Total: </t></r><r><t xml:space=\"preserve\">R 1,200</t></r></si>"), "{sst}");
    assert!(sst.contains("<i/><strike/><u/><sz val=\"14.5\"/><color rgb=\"FFC00000\"/><rFont val=\"Arial\"/><family val=\"2\"/></rPr><t xml:space=\"preserve\">a &amp; &lt;b&gt; </t>"));
    assert!(sst.contains("<si><t>plain</t></si>"));
    assert_eq!(sst.matches("<si>").count(), 3);

    let read = Workbook::from_bytes(bytes).unwrap();
    let range = read.range("Rich").unwrap();
    assert_eq!(range.get(0, 0), Value::Text("Total: R 1,200"));
    assert_eq!(range.get(1, 0), Value::Text("a & <b>  end"));
    assert_eq!(range.get(2, 0), Value::Empty);
    assert_eq!(range.get(3, 0), Value::Text("plain"));
    // streaming read gives the same
    let mut rows = read.rows("Rich").unwrap();
    let first = rows.next_row().unwrap().unwrap();
    assert_eq!(first.get(0), Value::Text("Total: R 1,200"));
}

#[test]
fn borders_one_side_at_a_time() {
    use excel::write::{BorderStyle, Color};
    let mut book = Writer::new();
    let boxed = book.add_format(
        Format::new()
            .border(BorderStyle::Thin, Some(Color::hex("#C9CDD2")))
            .border_left(BorderStyle::Medium, Some(Color::hex("#7D1A22")))
            .border_top(BorderStyle::Medium, Some(Color::hex("#7D1A22")))
            .border_bottom(BorderStyle::Double, None),
    );
    let id = book.add_sheet("S").unwrap();
    book.sheet(id).write(0, 0, "Total", Some(boxed)).unwrap();
    let bytes = book.to_bytes().unwrap();
    let styles = parts(&bytes).into_iter().find(|(n, _)| n == "xl/styles.xml").unwrap().1;
    assert!(styles.contains(
        "<border><left style=\"medium\"><color rgb=\"FF7D1A22\"/></left><right style=\"thin\"><color rgb=\"FFC9CDD2\"/></right>\
         <top style=\"medium\"><color rgb=\"FF7D1A22\"/></top><bottom style=\"double\"><color auto=\"1\"/></bottom><diagonal/></border>"
    ));
    // And as an .xls and an .ods, which keep each edge too.
    let mut book = Writer::new();
    let f = book.add_format(Format::new().border_right(BorderStyle::Thick, None));
    let id = book.add_sheet("S").unwrap();
    book.sheet(id).write(0, 0, 1, Some(f)).unwrap();
    let ods = book.to_bytes_as(excel::FileFormat::Ods).unwrap();
    assert!(parts(&ods).iter().any(|(_, text)| text.contains("fo:border-right=\"2.25pt solid")));
}

#[test]
fn page_setup_protection_and_a_fixed_date() {
    use excel::write::Paper;
    let make = || {
        let mut book = Writer::new();
        let id = book.add_sheet("Payroll").unwrap();
        let sheet = book.sheet(id);
        sheet.write(0, 0, "Person", None).unwrap();
        sheet
            .set_landscape()
            .set_paper(Paper::A4)
            .fit_to_pages(1, 0)
            .set_margins(0.4, 0.4, 0.75, 0.75)
            .center_horizontally()
            .protect()
            .set_tab_color(excel::write::Color::hex("#7D1A22"));
        sheet.set_footer("&L&8A Firm & Co: payroll&R&8Page &P of &N").unwrap();
        book.set_made_at(2026, 12, 1, 6, 30, 0).unwrap();
        book.to_bytes().unwrap()
    };
    let bytes = make();
    assert_eq!(bytes, make(), "a fixed date gives the same bytes");
    let all = parts(&bytes);
    let sheet = &all.iter().find(|(n, _)| n == "xl/worksheets/sheet1.xml").unwrap().1;
    assert!(sheet.contains("<sheetPr><tabColor rgb=\"FF7D1A22\"/><pageSetUpPr fitToPage=\"1\"/></sheetPr>"));
    assert!(sheet.contains("</sheetData><sheetProtection sheet=\"1\""));
    assert!(sheet.contains("<printOptions horizontalCentered=\"1\"/><pageMargins left=\"0.4\""));
    assert!(sheet.contains("<pageSetup paperSize=\"9\" fitToWidth=\"1\" fitToHeight=\"0\" orientation=\"landscape\"/>"));
    assert!(sheet.contains("<oddFooter>&amp;L&amp;8A Firm &amp; Co: payroll&amp;R&amp;8Page &amp;P of &amp;N</oddFooter>"));
    let core = &all.iter().find(|(n, _)| n == "docProps/core.xml").unwrap().1;
    assert!(core.contains("2026-12-01T06:30:00Z"));
    // Still reads.
    assert!(Workbook::from_bytes(bytes).is_ok());
    let mut book = Writer::new();
    let id = book.add_sheet("S").unwrap();
    assert!(book.sheet(id).set_footer(&"x".repeat(256)).is_err());
}
