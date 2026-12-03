//! Writes a workbook that uses hyperlinks, notes, a filter on a plain range and rich text, with
//! made-up data, for opening in Excel to check it opens without a repair.
//!
//! usage: cargo run --example write_features [out.xlsx]   (default: write_features.xlsx)
use excel::Area;
use excel::write::{Color, Format, Hyperlink, Note, Table, TableColumn, Workbook};

fn main() -> excel::Result<()> {
    let out = std::env::args().nth(1).unwrap_or_else(|| "write_features.xlsx".into());
    let mut book = Workbook::new();
    let head = book.add_format(Format::new().bold());
    let money = book.add_format(Format::new().num_format("#,##0.00"));
    let plain_link = book.add_format(Format::new().italic());
    let bold = Format::new().bold();
    let red = Format::new().italic().font_color(Color::rgb(0xC00000)).font_size(14.0);

    let sales = book.add_sheet("Sales")?;
    let rates = book.add_sheet("Rates 2026")?;

    let s = book.sheet(sales);
    for (c, h) in ["Region", "Rep", "Amount"].iter().enumerate() {
        s.write(0, c as u16, *h, Some(head))?;
    }
    let rows = [("North", "Sam", 1200.0), ("South", "Lee", 830.5), ("North", "Kim", 410.25), ("East", "Pat", 975.0)];
    for (i, (region, rep, amount)) in rows.iter().enumerate() {
        let r = i as u32 + 1;
        s.write(r, 0, *region, None)?.write(r, 1, *rep, None)?.write(r, 2, *amount, Some(money))?;
    }
    s.autofilter(Area::new(0, 0, 4, 2));
    s.write_rich(6, 0, &[("Total: ", Some(&bold)), ("R 3,415.75", None), (" (draft)", Some(&red))], None)?;

    s.hyperlink(8, 0, Hyperlink::url("https://example.com").text("Example site").tip("Opens the example site"), None)?;
    s.hyperlink(9, 0, Hyperlink::url("mailto:hello@example.com"), None)?;
    s.hyperlink(10, 0, Hyperlink::url("file:///C:/Reports/Sales%20Summary.xlsx").text("Summary file"), Some(plain_link))?;
    s.hyperlink(11, 0, Hyperlink::internal("'Rates 2026'!A1").text("Go to the rates").tip("Jump to the rates sheet"), None)?;

    s.note(0, 2, Note::new("Amounts are in rand, VAT excluded.").author("Alex"))?;
    s.note(2, 1, Note::new("Left the team in November.\nCheck before paying.").author("Alex").size(220, 90))?;
    s.note(4, 2, Note::new("No author on this one."))?;

    let r = book.sheet(rates);
    r.add_table(Table::new("Rates", Area::new(0, 0, 2, 1), vec![TableColumn::new("Code"), TableColumn::new("Rate")]))?;
    r.write(1, 0, "A", None)?.write(1, 1, 0.25, None)?.write(2, 0, "B", None)?.write(2, 1, 0.5, None)?;
    r.hyperlink(4, 0, Hyperlink::internal("Sales!A1").text("Back to sales"), None)?;
    r.hyperlink(5, 0, Hyperlink::url("https://example.com/rates?year=2026&type=a"), None)?;
    r.note(1, 1, Note::new("Rounded to two places."))?;
    r.write_rich(7, 0, &[("Rate ", None), ("table", Some(&bold))], None)?;

    book.save(&out)?;
    println!("wrote {out}");
    Ok(())
}
