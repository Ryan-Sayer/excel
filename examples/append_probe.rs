//! Appends copies of a table's last row (its typed-in values only, as a paste would) and saves.
//! usage: append_probe <in.xlsx> <table> <out.xlsx> <rows>
fn main() {
    let a: Vec<String> = std::env::args().collect();
    let (input, table, out, n): (&str, &str, &str, usize) = (&a[1], &a[2], &a[3], a[4].parse().unwrap());
    let t0 = std::time::Instant::now();
    let book = xlcraft::Workbook::open(input).unwrap();
    let t = book.table(table).unwrap();
    let range = book.range_with_formulas(&t.sheet).unwrap();
    let last = t.area.last_row;
    let te = std::time::Instant::now();
    let mut ed = xlcraft::Editor::open(input).unwrap();
    for k in 0..n {
        let mut row = xlcraft::TableAppend::new();
        for (i, c) in t.columns.iter().enumerate() {
            let col = t.area.first_col + i as u16;
            if c.formula.is_some() || range.formula(last, col).is_some() {
                continue;
            }
            let v = match range.get(last, col) {
                xlcraft::Value::Number(x) => xlcraft::NewValue::Number(x + k as f64),
                xlcraft::Value::Date(x) => xlcraft::NewValue::Date(x),
                xlcraft::Value::Text(s) => {
                    xlcraft::NewValue::Text(if std::env::var("PLAIN").is_ok() { s.to_string() } else { format!("{s} (test {k})") })
                }
                xlcraft::Value::Bool(b) => xlcraft::NewValue::Bool(b),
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
    let back = xlcraft::Workbook::open(out).unwrap();
    let t2 = back.table(table).unwrap();
    let r2 = back.range_with_formulas(&t2.sheet).unwrap();
    println!("table {} was {} now {}", table, t.area.name(), t2.area.name());
    for r in t2.area.last_row - n as u32 + 1..=t2.area.last_row {
        let cells: Vec<String> = (t2.area.first_col..=t2.area.last_col)
            .map(|c| match r2.formula(r, c) {
                Some(f) => xlcraft::formula::to_display(f),
                None => r2.get(r, c).to_text(),
            })
            .collect();
        println!("  row {}: {}", r + 1, cells.join(" | "));
    }
}
