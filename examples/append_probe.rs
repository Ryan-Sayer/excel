//! Shows `Editor::append` on a real workbook: appends copies of a table's last row (its typed-in
//! values only, as a paste would, so calculated columns fill themselves) and saves the result, then
//! reads it back and prints how long the edit took and the new rows as Excel shows them. Use it to
//! check an edit on your own file before you rely on it, and open the output in Excel.
//!
//! usage: cargo run --release --example append_probe -- <in.xlsx> <table> <out.xlsx> <rows>
//!
//! Set the environment variable `PLAIN` to copy text exactly instead of adding "(test N)" to it.
fn main() {
    let a: Vec<String> = std::env::args().collect();
    let (input, table, out, n): (&str, &str, &str, usize) = (&a[1], &a[2], &a[3], a[4].parse().unwrap());
    let t0 = std::time::Instant::now();
    let book = excel::Workbook::open(input).unwrap();
    let t = book.table(table).unwrap();
    let range = book.range_with_formulas(&t.sheet).unwrap();
    let last = t.area.last_row;
    let te = std::time::Instant::now();
    let mut ed = excel::Editor::open(input).unwrap();
    for k in 0..n {
        let mut row = excel::TableAppend::new();
        for (i, c) in t.columns.iter().enumerate() {
            let col = t.area.first_col + i as u16;
            if c.formula.is_some() || range.formula(last, col).is_some() {
                continue;
            }
            let v = match range.get(last, col) {
                excel::Value::Number(x) => excel::NewValue::Number(x + k as f64),
                excel::Value::Date(x) => excel::NewValue::Date(x),
                excel::Value::Text(s) => {
                    excel::NewValue::Text(if std::env::var("PLAIN").is_ok() { s.to_string() } else { format!("{s} (test {k})") })
                }
                excel::Value::Bool(b) => excel::NewValue::Bool(b),
                _ => continue,
            };
            row = row.set(&c.name, v);
        }
        ed.append(table, row).unwrap();
    }
    ed.save(out).unwrap();
    println!(
        "appended {n} rows: editor {:.0} ms (open, append, save), whole run {:.0} ms",
        te.elapsed().as_secs_f64() * 1e3,
        t0.elapsed().as_secs_f64() * 1e3
    );
    let back = excel::Workbook::open(out).unwrap();
    let t2 = back.table(table).unwrap();
    let r2 = back.range_with_formulas(&t2.sheet).unwrap();
    println!("table {} was {} now {}", table, t.area.name(), t2.area.name());
    for r in t2.area.last_row - n as u32 + 1..=t2.area.last_row {
        let cells: Vec<String> = (t2.area.first_col..=t2.area.last_col)
            .map(|c| match r2.formula(r, c) {
                Some(f) => excel::formula::to_display(f),
                None => r2.get(r, c).to_text(),
            })
            .collect();
        println!("  row {}: {}", r + 1, cells.join(" | "));
    }
}
