//! Writes a workbook full of the awkward cases other writers got wrong (made-up data), for opening in
//! Excel to check it opens without a repair.
//!
//! usage: cargo run --example write_edge_cases [out.xlsx]

use excel::Area;
use excel::write::{Chart, ChartKind, Hyperlink, Note, Series, Table, TableColumn, Workbook};

fn main() -> excel::Result<()> {
    let out = std::env::args().nth(1).unwrap_or_else(|| "target/write_edge_cases.xlsx".to_string());
    let mut book = Workbook::new();
    let names = ["Sheet-A", "It's", "Q1", "2026 Sales"];
    let ids: Vec<_> = names.iter().map(|n| book.add_sheet(n)).collect::<excel::Result<_>>()?;

    let s = book.sheet(ids[0]);
    // Control characters, U+FFFE, text that looks like an escape, and emoji at the length limit.
    s.write(0, 0, "tab\there, bell\u{7}, return\r, odd \u{FFFE}\u{FFFF}", None)?;
    s.write(1, 0, "literal _x000D_ text", None)?;
    s.write(2, 0, "😀".repeat(16_383).as_str(), None)?;
    // A table whose headings hold a tab, a return and escape-like text.
    let heads = ["a\tb", "c\rd", "e_x000D_f", "g\nh"];
    s.add_table(Table::new("Edge", Area::new(4, 0, 6, 3), heads.iter().map(|h| TableColumn::new(h)).collect()))?;
    for c in 0..4u16 {
        s.write(5, c, f64::from(c), None)?.write(6, c, f64::from(c) * 2.0, None)?;
    }
    // Row heights and hidden rows with no cells, newer functions typed in lower case.
    s.set_row_height(10, 40.0).set_row_height(30, 500.0).hide_row(12);
    s.formula(14, 0, "=xlookup(1,F6:F7,G6:G7)", None, 0.0)?;
    s.hyperlink(15, 0, Hyperlink::url("https://example.com/a?b=1&c=<2>").text("link with \"quotes\""), None)?;
    s.note(16, 0, Note::new("A note with <angle> & ampersand\nand two lines"))?;

    // A chart on each awkwardly named sheet, its range quoted as Excel wants.
    for (id, name) in ids.iter().zip(names) {
        let s = book.sheet(*id);
        s.write(20, 5, 1, None)?.write(21, 5, 3, None)?.write(22, 5, 2, None)?;
        s.insert_chart(24, 5, Chart::new(ChartKind::Line).title(name).series(Series::new("F21:F23")))?;
    }
    book.define_sheet_name(ids[1], "Local", "'It''s'!$A$1");
    book.save(&out)?;
    println!("{out}");
    Ok(())
}
