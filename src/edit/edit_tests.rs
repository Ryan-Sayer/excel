//! Adding tables, names and validations with the editor, then reading the file back and checking that
//! its parts are where Excel expects them. Made-up data only.

use super::structure::{SHEET_ORDER, WORKBOOK_ORDER, children, root};
use crate::write::{DataValidation, Rule, Table as WTable, TableColumn as WColumn, Workbook as Writer};
use crate::xml::{Event, Reader};
use crate::zip::Archive;
use crate::{Area, Editor, Error, NewTable, NewValue, TableAppend, Value, Workbook};

/// A ledger table, a lists sheet with no table yet, a merge, an existing rule and a name.
fn ledger() -> Vec<u8> {
    let mut w = Writer::new();
    let ledger = w.add_sheet("Ledger").unwrap();
    let lists = w.add_sheet("Lists").unwrap();
    {
        let s = w.sheet(lists);
        s.write(0, 0, "Insurer", None).unwrap();
        for (i, name) in ["Example Mutual", "Sample Assurance", "Placeholder Life"].iter().enumerate() {
            s.write(i as u32 + 1, 0, *name, None).unwrap();
        }
        s.write(0, 2, "Agency", None).unwrap().write(0, 3, 2026.0, None).unwrap().write(0, 5, "agency", None).unwrap();
        s.write(1, 2, "North Office", None).unwrap();
        s.write(0, 7, "merged", None).unwrap().merge(Area::parse("H1:I2").unwrap());
    }
    {
        let s = w.sheet(ledger);
        s.add_table(WTable::new(
            "Ledger",
            Area::parse("A1:C3").unwrap(),
            vec![WColumn::new("Date"), WColumn::new("Client"), WColumn::new("Insurer")],
        ))
        .unwrap();
        s.write(1, 1, "Client One", None).unwrap().write(2, 1, "Client Two", None).unwrap();
        s.data_validation(DataValidation::whole(Area::parse("F2:F9").unwrap(), "greaterThan", 0.0));
        s.conditional_format(&[Area::parse("A2:C3").unwrap()], Rule::Expression("=$B2=\"\"".into()), crate::write::Format::new().bold());
    }
    w.define_name("Zone", "=Lists!$C$2:$C$9");
    w.to_bytes().unwrap()
}

fn part(bytes: &[u8], name: &str) -> String {
    let a = Archive::new(bytes.to_vec()).unwrap();
    String::from_utf8(a.read(name).unwrap()).unwrap()
}

fn rank(order: &[&[u8]], name: &[u8]) -> Option<usize> {
    order.iter().position(|n| *n == name)
}

/// The children of each part's root come in schema order, every relationship points at a part, and
/// every part has a content type.
fn check_package(bytes: &[u8]) {
    let a = Archive::new(bytes.to_vec()).unwrap();
    let ct = String::from_utf8(a.read("[Content_Types].xml").unwrap()).unwrap();
    for e in a.entries() {
        let name = &e.name;
        let ext = name.rsplit('.').next().unwrap();
        assert!(
            ct.contains(&format!("PartName=\"/{name}\"")) || ct.contains(&format!("Extension=\"{ext}\"")),
            "{name} has no content type"
        );
        if name.ends_with(".rels") {
            let source = name.replace("_rels/", "").trim_end_matches(".rels").to_string();
            for rel in crate::package::read_rels(&a, &source).unwrap() {
                assert!(rel.external || a.contains(&rel.target), "{name} points at {} which is not there", rel.target);
            }
        }
        let order = if name.starts_with("xl/worksheets/") {
            SHEET_ORDER
        } else if name == "xl/workbook.xml" {
            WORKBOOK_ORDER
        } else {
            continue;
        };
        let xml = a.read(name).unwrap();
        let r = root(&xml, name).unwrap();
        let (kids, _) = children(&xml, r.content);
        let ranks: Vec<usize> = kids.iter().filter_map(|k| rank(order, &k.name)).collect();
        assert!(
            ranks.windows(2).all(|w| w[0] < w[1]),
            "{name}: children out of order: {:?}",
            kids.iter().map(|k| String::from_utf8_lossy(&k.name)).collect::<Vec<_>>()
        );
        // Counts match what the containers hold.
        for k in &kids {
            let mut rd = Reader::new(&xml[k.start..k.end]);
            if let Event::Start(t) = rd.next()
                && let Some(count) = t.attr_str(b"count").and_then(|c| c.parse::<usize>().ok())
            {
                let gt = k.start + memchr::memchr(b'>', &xml[k.start..]).unwrap();
                let (inside, _) = children(&xml, gt + 1);
                assert_eq!(count, inside.len(), "{name}: count of {}", String::from_utf8_lossy(&k.name));
            }
        }
    }
}

#[test]
fn a_lookup_table_a_name_and_a_dropdown_round_trip() {
    let mut ed = Editor::from_bytes(ledger()).unwrap();
    ed.add_table("Lists", NewTable::new("Insurers", Area::parse("A1:A4").unwrap())).unwrap();
    ed.define_name("InsurerList", "=Insurers[Insurer]", None).unwrap();
    ed.add_data_validation(
        "Ledger",
        DataValidation::list_from(Area::parse("C2:C3").unwrap(), "=InsurerList")
            .warning()
            .error_message("Unknown insurer", "Pick one from the list"),
    )
    .unwrap();
    ed.add_data_validation("Lists", DataValidation::list_of(Area::parse("B2:B9").unwrap(), &["Yes", "No"]).allow_blank(false)).unwrap();
    // Rows added to the ledger stretch the new rule with it.
    ed.append("Ledger", TableAppend::new().set("Client", "Client Three").set("Insurer", "Sample Assurance")).unwrap();
    let out = ed.to_bytes().unwrap();
    check_package(&out);

    let book = Workbook::from_bytes(out.clone()).unwrap();
    let t = book.table("insurers").unwrap();
    assert_eq!((t.sheet.as_str(), t.area.name(), t.columns[0].name.as_str()), ("Lists", "A1:A4".to_string(), "Insurer"));
    assert_eq!(book.table("Ledger").unwrap().area.name(), "A1:C4");
    let names: Vec<(&str, &str)> = book.defined_names().iter().map(|n| (n.name.as_str(), n.formula.as_str())).collect();
    assert_eq!(names, [("InsurerList", "Insurers[Insurer]"), ("Zone", "Lists!$C$2:$C$9")]);

    let rules = book.data_validations("Ledger").unwrap();
    assert_eq!(rules.len(), 2);
    assert_eq!((rules[0].kind.as_str(), rules[0].sqref.as_str()), ("whole", "F2:F9"));
    let dd = &rules[1];
    assert_eq!((dd.kind.as_str(), dd.sqref.as_str(), dd.formula1.as_deref()), ("list", "C2:C4", Some("InsurerList")));
    assert_eq!(
        (dd.error_style.as_str(), dd.error_title.as_deref(), dd.error.as_deref()),
        ("warning", Some("Unknown insurer"), Some("Pick one from the list"))
    );
    assert!(dd.allow_blank && dd.show_dropdown);
    let lists = book.data_validations("Lists").unwrap();
    assert_eq!(lists.len(), 1);
    assert_eq!(lists[0].formula1.as_deref(), Some("\"Yes,No\""));
    assert!(!lists[0].allow_blank);

    // The new table's part, its relationship and its content type.
    let a = Archive::new(out.clone()).unwrap();
    assert!(a.contains("xl/tables/table2.xml"));
    let table = part(&out, "xl/tables/table2.xml");
    assert!(table.contains("id=\"2\" name=\"Insurers\"") && table.contains("<tableColumn id=\"1\" name=\"Insurer\"/>"), "{table}");
    assert!(part(&out, "[Content_Types].xml").contains("PartName=\"/xl/tables/table2.xml\""));
    let lists_xml = part(&out, "xl/worksheets/sheet2.xml");
    assert!(lists_xml.contains("<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>"), "{lists_xml}");
    assert!(part(&out, "xl/worksheets/_rels/sheet2.xml.rels").contains("Target=\"../tables/table2.xml\""));
    // The cells of the lists sheet did not move.
    assert_eq!(book.range("Lists").unwrap().get(2, 0), Value::Text("Sample Assurance"));
}

#[test]
fn headings_come_from_the_header_row_as_excel_makes_them() {
    let mut ed = Editor::from_bytes(ledger()).unwrap();
    // C1 "Agency", D1 2026 (a number), E1 empty, F1 "agency" (taken, ignoring case).
    ed.add_table("Lists", NewTable::new("Agencies", Area::parse("C1:F3").unwrap()).style("Table Style Light 9").without_filter()).unwrap();
    let out = ed.to_bytes().unwrap();
    check_package(&out);
    let book = Workbook::from_bytes(out.clone()).unwrap();
    let t = book.table("Agencies").unwrap();
    let names: Vec<&str> = t.columns.iter().map(|c| c.name.as_str()).collect();
    assert_eq!(names, ["Agency", "2026", "Column3", "agency2"]);
    let r = book.range("Lists").unwrap();
    assert_eq!((r.get(0, 3), r.get(0, 4), r.get(0, 5)), (Value::Text("2026"), Value::Text("Column3"), Value::Text("agency2")));
    let xml = part(&out, "xl/tables/table2.xml");
    assert!(xml.contains("TableStyleLight9") && !xml.contains("autoFilter"), "{xml}");
}

#[test]
fn headings_can_be_given_and_rows_appended_to_a_new_table() {
    let mut ed = Editor::from_bytes(ledger()).unwrap();
    ed.set_cell("Lists", 5, 10, "Code").unwrap();
    ed.add_table("lists", NewTable::new("Codes", Area::parse("K6:L7").unwrap()).columns(&["Code", "Label"])).unwrap();
    ed.append("Codes", TableAppend::new().set("Code", "X1").set("Label", "First")).unwrap();
    let out = ed.to_bytes().unwrap();
    check_package(&out);
    let book = Workbook::from_bytes(out).unwrap();
    assert_eq!(book.table("Codes").unwrap().area.name(), "K6:L8");
    let r = book.range("Lists").unwrap();
    assert_eq!((r.get(5, 10), r.get(5, 11), r.get(7, 10)), (Value::Text("Code"), Value::Text("Label"), Value::Text("X1")));
}

#[test]
fn clashes_are_refused() {
    let mut ed = Editor::from_bytes(ledger()).unwrap();
    let new = |n: &str, a: &str| NewTable::new(n, Area::parse(a).unwrap());
    // Names taken by a table or a defined name, ignoring case.
    assert!(matches!(ed.add_table("Lists", new("ledger", "A1:A4")), Err(Error::Invalid(_))));
    assert!(matches!(ed.add_table("Lists", new("ZONE", "A1:A4")), Err(Error::Invalid(_))));
    assert!(matches!(ed.add_table("Lists", new("A1", "A1:A4")), Err(Error::Invalid(_))));
    // Overlaps, merged cells, a header with nothing under it.
    assert!(matches!(ed.add_table("Ledger", new("Other", "C3:D9")), Err(Error::Invalid(_))));
    assert!(matches!(ed.add_table("Lists", new("Other", "G1:H3")), Err(Error::Unsupported(_))));
    assert!(matches!(ed.add_table("Lists", new("Other", "A1:B1")), Err(Error::Invalid(_))));
    assert!(matches!(ed.add_table("Nope", new("Other", "A1:A4")), Err(Error::NoSuchSheet(_))));
    // Given headings must fit the area and differ.
    assert!(ed.add_table("Lists", new("Other", "A1:B4").columns(&["One"])).is_err());
    assert!(ed.add_table("Lists", new("Other", "A1:B4").columns(&["One", "ONE"])).is_err());
    // One new table, then another over it or with its name.
    ed.add_table("Lists", new("Insurers", "A1:A4")).unwrap();
    assert!(ed.add_table("Lists", new("Insurers2", "A3:A6")).is_err());
    assert!(ed.add_table("Ledger", new("INSURERS", "J1:J4")).is_err());
    assert!(ed.define_name("insurers", "=Lists!$A$1", None).is_err());
    // Names.
    assert!(ed.define_name("Has Space", "=Lists!$A$1", None).is_err());
    assert!(ed.define_name("R1C1", "=Lists!$A$1", None).is_err());
    assert!(ed.define_name("Fine", "", None).is_err());
    assert!(matches!(ed.remove_name("Missing", None), Err(Error::Invalid(_))));
    assert!(ed.remove_name("Zone", Some("Lists")).is_err()); // Zone is a workbook name, not local
    // Rules Excel cannot store.
    let long = "x".repeat(300);
    assert!(ed.add_data_validation("Ledger", DataValidation::list_from(Area::parse("A2").unwrap(), &long)).is_err());
}

#[test]
fn names_are_replaced_removed_and_kept_in_order() {
    let mut ed = Editor::from_bytes(ledger()).unwrap();
    ed.define_name("zone", "=Lists!$C$2:$C$20", None).unwrap(); // replaces Zone
    ed.define_name("Agents", "=Lists!$F$2:$F$9", None).unwrap();
    ed.define_name("Local", "=Ledger!$A$1", Some("Ledger")).unwrap();
    ed.define_name("Gone", "=1", None).unwrap();
    ed.remove_name("gone", None).unwrap();
    let out = ed.to_bytes().unwrap();
    check_package(&out);
    let book = Workbook::from_bytes(out.clone()).unwrap();
    let names: Vec<(&str, &str, Option<usize>)> =
        book.defined_names().iter().map(|n| (n.name.as_str(), n.formula.as_str(), n.sheet)).collect();
    assert_eq!(names, [("Agents", "Lists!$F$2:$F$9", None), ("Local", "Ledger!$A$1", Some(0)), ("zone", "Lists!$C$2:$C$20", None)]);
    assert!(part(&out, "xl/workbook.xml").contains("fullCalcOnLoad=\"1\""));

    let mut ed = Editor::from_bytes(out).unwrap();
    for n in ["Agents", "zone"] {
        ed.remove_name(n, None).unwrap();
    }
    ed.remove_name("Local", Some("Ledger")).unwrap();
    let out = ed.to_bytes().unwrap();
    check_package(&out);
    assert!(Workbook::from_bytes(out.clone()).unwrap().defined_names().is_empty());
    assert!(!part(&out, "xl/workbook.xml").contains("definedNames"));
}

#[test]
fn set_cell_beside_a_table_and_past_the_used_area() {
    let mut ed = Editor::from_bytes(ledger()).unwrap();
    ed.set_cell("Ledger", 1, 3, "beside").unwrap(); // D2, just right of the table
    ed.set_cell("Ledger", 40, 30, 7.5).unwrap(); // AE41, far past it
    ed.set_cell("Ledger", 3, 1, NewValue::Text("under".into())).unwrap(); // B4, under the table
    let out = ed.to_bytes().unwrap();
    check_package(&out);
    let xml = part(&out, "xl/worksheets/sheet1.xml");
    assert!(xml.contains("<dimension ref=\"A1:AE41\"/>"), "{}", &xml[..300]);
    let book = Workbook::from_bytes(out).unwrap();
    let r = book.range("Ledger").unwrap();
    assert_eq!((r.get(1, 3), r.get(40, 30), r.get(3, 1)), (Value::Text("beside"), Value::Number(7.5), Value::Text("under")));
    assert_eq!(book.table("Ledger").unwrap().area.name(), "A1:C3"); // set_cell does not grow tables
}

#[test]
fn a_sheet_without_cells_or_relationships_gets_its_table() {
    let mut w = Writer::new();
    w.add_sheet("Empty").unwrap();
    let mut ed = Editor::from_bytes(w.to_bytes().unwrap()).unwrap();
    ed.add_table("Empty", NewTable::new("Fresh", Area::parse("B2:C3").unwrap()).columns(&["One", "Two"])).unwrap();
    ed.add_data_validation("Empty", DataValidation::list_of(Area::parse("B3").unwrap(), &["a", "b"])).unwrap();
    let out = ed.to_bytes().unwrap();
    check_package(&out);
    let book = Workbook::from_bytes(out.clone()).unwrap();
    assert_eq!(book.table("Fresh").unwrap().columns.len(), 2);
    assert_eq!(book.data_validations("Empty").unwrap().len(), 1);
    assert!(part(&out, "xl/tables/table1.xml").contains(" id=\"1\" "));
}

#[test]
fn reading_validations_from_other_formats() {
    let book = Workbook::from_csv("a,b\n1,2\n", &crate::CsvOptions::default()).unwrap();
    assert!(book.data_validations(book.sheet_names()[0]).unwrap().is_empty());
    let mut w = Writer::new();
    w.add_sheet("S").unwrap();
    let xls = w.to_bytes_as(crate::FileFormat::Xls).unwrap();
    assert!(matches!(Workbook::from_bytes(xls).unwrap().data_validations("S"), Err(Error::Unsupported(_))));
}
