//! Writes `scales_demo.xlsx` (made-up data) with data bars, colour scales and sparklines.
use excel::Area;
use excel::write::{Color, SparklineKind, Sparklines, Workbook};
fn main() -> excel::Result<()> {
    let mut book = Workbook::new();
    let id = book.add_sheet("Month by month")?;
    let s = book.sheet(id);
    let rows = [[120.0, 80.5, 0.0, 145.25, 90.0], [-20.0, 35.0, 60.0, 15.0, 40.0], [10.0, 20.0, 30.0, 40.0, 50.0]];
    for (r, v) in rows.iter().enumerate() {
        s.write(r as u32 + 1, 0, format!("Person {}", r + 1).as_str(), None)?;
        for (c, x) in v.iter().enumerate() {
            s.write(r as u32 + 1, c as u16 + 1, *x, None)?;
        }
    }
    s.data_bars(&[Area::new(1, 5, 3, 5)], Color::hex("#7D1A22"));
    s.colour_scale(&[Area::new(1, 1, 3, 4)], &[Color::WHITE, Color::hex("#63BE7B")])?;
    s.add_sparklines(
        Sparklines::new(SparklineKind::Column)
            .at(1, 6, "'Month by month'!B2:F2")
            .at(2, 6, "'Month by month'!B3:F3")
            .at(3, 6, "'Month by month'!B4:F4")
            .colour(Color::hex("#7D1A22"))
            .negative(Color::hex("#C00000"))
            .high(Color::hex("#1E5B2E"))
            .axis(),
    )?;
    s.add_sparklines(
        Sparklines::new(SparklineKind::Line).at(1, 7, "'Month by month'!B2:F2").markers(Color::BLACK).last(Color::hex("#C00000")),
    )?;
    s.add_sparklines(Sparklines::new(SparklineKind::WinLoss).at(2, 7, "'Month by month'!B3:F3"))?;
    book.save(std::env::args().nth(1).unwrap_or("scales_demo.xlsx".into()))?;
    Ok(())
}
