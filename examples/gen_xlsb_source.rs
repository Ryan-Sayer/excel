//! Writes the made-up workbook `tests/xlsb/source.xlsx`, which Excel then saved as the `.xlsb` test files.
//! It holds every kind of cell, dates, formulas of many shapes, merged cells, a hidden sheet and names.
//!
//! usage: cargo run --example gen_xlsb_source -- tests/xlsb/source.xlsx
use excel::write::{CellValue, Format, Workbook};
use excel::{Area, CellError};

fn main() -> Result<(), excel::Error> {
    let out = std::env::args().nth(1).expect("output path");
    let mut w = Workbook::new();
    let date = w.add_format(Format::new().num_format("dd mmm yyyy"));
    let stamp = w.add_format(Format::new().num_format("yyyy-mm-dd hh:mm"));
    let clock = w.add_format(Format::new().num_format("h:mm"));
    let money = w.add_format(Format::new().num_format("R #,##0.00"));
    let pct = w.add_format(Format::new().num_format("0.0%"));
    let bold = w.add_format(Format::new().bold());

    let data = w.add_sheet("Data")?;
    let s = w.sheet(data);
    for (c, h) in ["Item", "Qty", "Price", "Date", "Flag", "Note"].iter().enumerate() {
        s.write(0, c as u16, *h, Some(bold))?;
    }
    s.write(1, 0, "Pen", None)?.write(1, 1, 3, None)?.write(1, 2, 12.5, None)?.write(1, 3, CellValue::Date(46327.0), Some(date))?;
    s.write(1, 4, true, None)?.write(1, 5, "plain", None)?;
    let long = "long text ".repeat(30);
    s.write(2, 0, "Ruler \u{394} \u{fc} \u{1F600}", None)?.write(2, 1, 1_000_000, None)?.write(2, 2, 0.1, None)?;
    s.write(2, 3, CellValue::Date(46327.5), Some(stamp))?.write(2, 4, false, None)?.write(2, 5, long.as_str(), None)?;
    s.write(3, 0, "Pen", None)?.write(3, 1, -7, None)?.write(3, 2, 1234.56, Some(money))?.write(
        3,
        3,
        CellValue::Date(0.75),
        Some(clock),
    )?;
    s.write(3, 4, true, None)?;
    s.write(4, 0, "Percent", None)?.write(4, 1, 0.05, Some(pct))?.write(4, 2, 1e300, None)?.write(4, 3, 123456789.123456, None)?;
    s.write(5, 0, "Edges", None)?.write(5, 1, 536870911, None)?.write(5, 2, 536870912, None)?.write(5, 3, -536870912, None)?;
    s.write(5, 4, 0.000001, None)?.write(5, 5, 1.5, None)?;
    s.write(6, 0, "Blank styled", None)?.write(6, 1, CellValue::Blank, Some(money))?;
    s.write(6, 2, CellValue::Error(CellError::NotAvailable), None)?.write(6, 3, CellValue::Error(CellError::Div0), None)?;
    s.write(6, 4, CellValue::Error(CellError::Ref), None)?.write(6, 5, CellValue::Error(CellError::Name), None)?;
    s.write(7, 0, "Errors", None)?.write(7, 1, CellValue::Error(CellError::Null), None)?.write(
        7,
        2,
        CellValue::Error(CellError::Num),
        None,
    )?;
    s.write(7, 3, CellValue::Error(CellError::Value), None)?;
    s.write(20, 0, "after a gap", None)?;
    s.write(5000, 200, "far away", None)?;
    s.write(5001, 0, 0.0, None)?.write(5001, 1, -0.5, None)?.write(5001, 2, 100.0, None)?.write(5001, 3, 0.25, None)?;
    s.write(5001, 4, 12345678.9, None)?.write(5001, 5, 3.0, None)?;

    let calc = w.add_sheet("Calc")?;
    let s = w.sheet(calc);
    s.write(0, 0, 10, None)?.write(1, 0, 20, None)?;
    s.formula(2, 0, "=SUM(A1:A2)", None, 30.0)?;
    for r in 0..5u32 {
        s.write(r, 1, f64::from(r + 1), None)?;
        s.formula(r, 2, &format!("=B{}*2", r + 1), None, f64::from((r + 1) * 2))?;
    }
    s.formula(3, 0, "=A1&\"x\"", None, "10x")?;
    s.formula(4, 0, "=A1>5", None, true)?;
    s.formula(5, 0, "=1/0", None, CellValue::Error(CellError::Div0))?;
    s.formula(6, 0, "=DATE(2026,11,1)", Some(date), CellValue::Date(46327.0))?;
    s.formula(7, 0, "=Data!B2*2", None, 6.0)?;
    s.formula(8, 0, "=IF(A1>5,\"big\",\"small\")", None, "big")?;
    s.formula(9, 0, "=ROUND(A1/3,2)+MAX(A1:A2,1)", None, 23.33)?;
    s.formula(10, 0, "=\"\"", None, "")?;
    s.formula(11, 0, "=-A1^2", None, 100.0)?;
    s.formula(12, 0, "=SUM(Total,Rate)", None, 30.15)?;

    // Formulas of every shape. No cached results: Excel works them out, so only the text is compared.
    let f = w.add_sheet("Formulas")?;
    w.set_shared_formulas(true);
    let s = w.sheet(f);
    for r in 0..10u32 {
        s.write(r, 0, f64::from(r + 1), None)?;
        s.formula(r, 1, &format!("=A{}*2+Calc!$A$1", r + 1), None, CellValue::Blank)?;
    }
    let list = [
        "=SUM(Data!B2:B4)",
        "=COUNTIF(Data!A:A,\"Pen\")",
        "=SUM(15:15)",
        "='Q1 \u{3a3} report'!A1&\" ok\"",
        "=A1%+(1+2)*3",
        "=IFERROR(1/0,0)",
        "=TEXT(A1,\"0.00\")",
        "=VLOOKUP(A2,A1:B10,2,FALSE)",
        "=AND(A1>1,OR(A1<3,A1=5))",
        "=NOT(TRUE)",
        "=CHOOSE(2,\"a\",\"b\")",
        "=PI()+ROW()",
        "=SUMIF(A1:A10,\">3\",B1:B10)",
        "=INDEX(A1:B10,2,2)",
        "=\"say \"\"hi\"\"\"",
        "=#REF!",
        "=SUM($A$1:$A$3,A5)",
        "=A1^2<>4",
        "=XLOOKUP(2,A1:A10,B1:B10)",
        "=SUM(Merged!A1:B3)",
        "=-(A1+A2)",
        "=LEFT(\"abc\",2)&MID(\"abcdef\",2,3)",
        "=COUNTIFS(A1:A10,\">1\",B1:B10,\">2\")",
        "=SUMIFS(B1:B10,A1:A10,\">1\")",
        "=AVERAGEIF(A1:A10,\">1\")",
        "=AVERAGEIFS(B1:B10,A1:A10,\">1\")",
        "=ROUND(AVERAGE(A1:A10),1)",
    ];
    for (i, text) in list.iter().enumerate() {
        s.formula(i as u32, 3, text, None, CellValue::Blank)?;
    }

    let merged = w.add_sheet("Merged")?;
    let s = w.sheet(merged);
    s.write(0, 0, "Title", Some(bold))?.merge(Area::new(0, 0, 0, 2));
    s.write(1, 3, "block", None)?.merge(Area::new(1, 3, 2, 4));
    s.write(4, 0, "below", None)?;

    let hidden = w.add_sheet("Hidden one")?;
    w.sheet(hidden).write(0, 0, "secret", None)?.hide();

    let odd = w.add_sheet("Q1 \u{3a3} report")?;
    w.sheet(odd).write(0, 0, "unicode name", None)?;

    w.define_name("Total", "=Calc!$A$3");
    w.define_name("Rate", "=0.15");
    w.define_sheet_name(merged, "Local", "=Merged!$A$1:$C$1");
    w.save(&out)?;
    Ok(())
}
