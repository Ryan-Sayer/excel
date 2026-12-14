//! Write a workbook, read it back, edit it, read it again. Made-up data only.

use excel::write::{CellValue, Color, DataValidation, Format, Rule, Table, TableColumn, Workbook as Writer};
use excel::{Area, Editor, NewValue, TableAppend, Value, Workbook};

fn sample() -> Vec<u8> {
    let mut wb = Writer::new();
    let money = wb.add_format(Format::new().num_format("#,##0.00"));
    let month = wb.add_format(Format::new().num_format("mmm yyyy"));
    let head = wb.add_format(Format::new().bold().fill(Color::hex("#1F3864")).font_color(Color::WHITE));
    let data = wb.add_sheet("Data").unwrap();
    let rates = wb.add_sheet("Rates").unwrap();
    {
        let s = wb.sheet(rates);
        s.add_table(Table::new("Rates", Area::new(0, 0, 2, 1), vec![TableColumn::new("Code"), TableColumn::new("Rate")])).unwrap();
        s.write(1, 0, "A", None).unwrap().write(1, 1, 0.25, None).unwrap();
        s.write(2, 0, "B", None).unwrap().write(2, 1, 0.5, None).unwrap();
    }
    {
        let s = wb.sheet(data);
        s.add_table(Table::new(
            "Ledger",
            Area::new(0, 0, 3, 4),
            vec![
                TableColumn::new("Month").format(month),
                TableColumn::new("Code"),
                TableColumn::new("Amount").format(money),
                TableColumn::new("Rate").formula("=XLOOKUP([@Code],Rates[Code],Rates[Rate])"),
                TableColumn::new("Share").formula("=[@Amount]*[@Rate]").format(money),
            ],
        ))
        .unwrap();
        let rows = [("A", 100.0), ("B", 200.0), ("A", 50.5)];
        for (i, (code, amount)) in rows.iter().enumerate() {
            let r = i as u32 + 1;
            s.write(r, 0, CellValue::Date(excel::date::serial(2026, 11, 1)), Some(month)).unwrap();
            s.write(r, 1, *code, None).unwrap();
            s.write(r, 2, *amount, Some(money)).unwrap();
        }
        s.write(7, 0, "Total", Some(head)).unwrap();
        s.formula(7, 2, "=SUM(Ledger[Amount])", Some(money), 350.5).unwrap();
        s.formula(8, 2, "=ROWS(FILTER(Ledger[Code],Ledger[Code]=\"A\"))", None, 2.0).unwrap();
        s.conditional_format(&[Area::new(1, 0, 3, 4)], Rule::Expression("=ISNA($D2)".into()), Format::new().fill(Color::hex("#FFC7CE")));
        s.data_validation(DataValidation::list_from(Area::new(1, 1, 100, 1), "=Rates[Code]").warning());
        s.set_column_width(0, 4, 14.0).freeze_panes(1, 0);
        for r in 10..20 {
            s.formula(r, 0, "=$C$8/2", None, 175.25).unwrap();
        }
    }
    wb.define_name("Codes", "=Rates!$A$2:$A$3");
    wb.to_bytes().unwrap()
}

#[test]
fn written_workbook_reads_back() {
    let book = Workbook::from_bytes(sample()).unwrap();
    assert_eq!(book.sheet_names(), ["Data", "Rates"]);
    let range = book.range_with_formulas("Data").unwrap();
    assert_eq!(range.get(0, 4), Value::Text("Share"));
    assert_eq!(range.get(1, 0), Value::Date(excel::date::serial(2026, 11, 1)));
    assert_eq!(range.get(2, 1), Value::Text("B"));
    assert_eq!(range.get(3, 2), Value::Number(50.5));
    assert_eq!(range.get(7, 2), Value::Number(350.5));
    assert_eq!(range.formula(1, 3), Some("_xlfn.XLOOKUP(Ledger[[#This Row],[Code]],Rates[Code],Rates[Rate])"));
    assert_eq!(range.formula(8, 2).map(excel::formula::to_display).as_deref(), Some("=ROWS(FILTER(Ledger[Code],Ledger[Code]=\"A\"))"));
    // a shared run reads back spelled out in every cell
    for r in 10..20 {
        assert_eq!(range.formula(r, 0), Some("$C$8/2"), "row {r}");
    }
    let table = book.table("ledger").unwrap();
    assert_eq!(table.area, Area::new(0, 0, 3, 4));
    assert_eq!(table.columns[4].formula.as_deref(), Some("Ledger[[#This Row],[Amount]]*Ledger[[#This Row],[Rate]]"));
    assert_eq!(book.defined_names()[0].name, "Codes");

    // the parallel values-only read gives the same values as the streaming read
    let values = book.range("Data").unwrap();
    for r in 0..20 {
        for c in 0..5 {
            assert_eq!(values.get(r, c), range.get(r, c));
        }
    }
}

#[test]
fn appending_to_a_table_fills_its_formulas_and_grows_it() {
    let mut ed = Editor::from_bytes(sample()).unwrap();
    ed.append(
        "Ledger",
        TableAppend::new().set("Month", NewValue::Date(excel::date::serial(2026, 12, 1))).set("Code", "B").set("Amount", 10.0),
    )
    .unwrap();
    ed.append("Ledger", TableAppend::new().set("Code", "A & <B>").set("Amount", 20.0)).unwrap();
    assert!(ed.append("Ledger", TableAppend::new().set("Nope", 1.0)).is_err());
    ed.set_cell("Rates", 2, 1, 0.75).unwrap();
    let bytes = ed.to_bytes().unwrap();

    let book = Workbook::from_bytes(bytes).unwrap();
    let table = book.table("Ledger").unwrap();
    assert_eq!(table.area, Area::new(0, 0, 5, 4));
    let range = book.range_with_formulas("Data").unwrap();
    assert_eq!(range.get(4, 0), Value::Date(excel::date::serial(2026, 12, 1)));
    assert_eq!(range.get(4, 2), Value::Number(10.0));
    assert_eq!(range.get(5, 1), Value::Text("A & <B>"));
    assert_eq!(range.formula(5, 4), Some("Ledger[[#This Row],[Amount]]*Ledger[[#This Row],[Rate]]"));
    assert_eq!(range.formula(5, 3), Some("_xlfn.XLOOKUP(Ledger[[#This Row],[Code]],Rates[Code],Rates[Rate])"));
    // the new rows take the column formats of the rows above
    assert_eq!(range.style(4, 2), range.style(3, 2));
    assert_eq!(range.style(4, 0), range.style(3, 0));
    // cells below the table that were already there are untouched
    assert_eq!(range.get(7, 0), Value::Text("Total"));
    assert_eq!(range.formula(10, 0), Some("$C$8/2"));
    assert_eq!(book.range("Rates").unwrap().get(2, 1), Value::Number(0.75));
}

#[test]
fn rows_below_a_table_block_an_append() {
    let mut wb = Writer::new();
    let s = wb.add_sheet("S").unwrap();
    wb.sheet(s).add_table(Table::new("T", Area::new(0, 0, 1, 0), vec![TableColumn::new("x")])).unwrap();
    wb.sheet(s).write(1, 0, 1.0, None).unwrap().write(2, 0, "in the way", None).unwrap();
    let mut ed = Editor::from_bytes(wb.to_bytes().unwrap()).unwrap();
    ed.append("T", TableAppend::new().set("x", 2.0)).unwrap();
    assert!(ed.to_bytes().is_err());
}

/// A table with two data rows, then `below` writes whatever sits under it.
fn table_with_below(below: impl FnOnce(&mut excel::write::Worksheet, excel::write::FormatId)) -> Vec<u8> {
    let mut wb = Writer::new();
    let money = wb.add_format(Format::new().num_format("#,##0.00"));
    let s = wb.add_sheet("S").unwrap();
    let sheet = wb.sheet(s);
    sheet
        .add_table(Table::new("T", Area::new(0, 0, 2, 1), vec![TableColumn::new("Name"), TableColumn::new("Amount").format(money)]))
        .unwrap();
    sheet.write(1, 0, "One", None).unwrap().write(1, 1, 1.0, Some(money)).unwrap();
    sheet.write(2, 0, "Two", None).unwrap().write(2, 1, 2.0, Some(money)).unwrap();
    below(sheet, money);
    wb.to_bytes().unwrap()
}

#[test]
fn blank_rows_under_a_table_are_taken_over_by_an_append() {
    // Rows 4 and 5 are Excel's leftovers under a table: one with only a height, one with styled blank cells.
    let bytes = table_with_below(|s, money| {
        s.set_row_height(3, 15.0);
        s.write(4, 0, excel::write::CellValue::Blank, Some(money))
            .unwrap()
            .write(4, 1, excel::write::CellValue::Blank, Some(money))
            .unwrap();
        s.write(4, 5, "beside the table", None).unwrap();
    });
    let mut ed = Editor::from_bytes(bytes).unwrap();
    ed.append("T", TableAppend::new().set("Name", "Three").set("Amount", 3.0)).unwrap();
    ed.append("T", TableAppend::new().set("Name", "Four").set("Amount", 4.0)).unwrap();
    let book = Workbook::from_bytes(ed.to_bytes().unwrap()).unwrap();
    assert_eq!(book.table("T").unwrap().area, Area::new(0, 0, 4, 1));
    let range = book.range("S").unwrap();
    assert_eq!(range.get(3, 0), Value::Text("Three"));
    assert_eq!(range.get(3, 1), Value::Number(3.0));
    assert_eq!(range.get(4, 0), Value::Text("Four"));
    assert_eq!(range.get(4, 1), Value::Number(4.0));
    // what sat beside the table in that row is still there
    assert_eq!(range.get(4, 5), Value::Text("beside the table"));
}

#[test]
fn a_value_under_a_table_still_blocks_an_append() {
    let bytes = table_with_below(|s, money| {
        s.write(3, 0, excel::write::CellValue::Blank, Some(money)).unwrap();
        s.write(4, 1, 99.0, None).unwrap();
    });
    let mut ed = Editor::from_bytes(bytes.clone()).unwrap();
    ed.append("T", TableAppend::new().set("Name", "Three")).unwrap();
    assert!(ed.to_bytes().is_ok(), "row 5 is out of reach of one new row");
    let mut ed = Editor::from_bytes(bytes).unwrap();
    ed.append("T", TableAppend::new().set("Name", "Three")).unwrap();
    ed.append("T", TableAppend::new().set("Name", "Four")).unwrap();
    let err = ed.to_bytes().unwrap_err();
    assert!(matches!(err, excel::Error::Unsupported(ref m) if m.contains("values below table T")), "{err}");
}
