//! Compares two workbooks sheet by sheet: values, and formulas as Excel shows them. For each sheet it
//! prints how many cells differ and the first few differences. Handy for checking that an edit changed
//! only what you meant it to.
//!
//! usage: cargo run --release --example diff_books -- <a.xlsx> <b.xlsx>
fn main() {
    let a: Vec<String> = std::env::args().collect();
    let (x, y) = (excel::Workbook::open(&a[1]).unwrap(), excel::Workbook::open(&a[2]).unwrap());
    for name in x.sheet_names() {
        let (rx, ry) = (x.range_with_formulas(name).unwrap(), y.range_with_formulas(name).unwrap());
        let area = match (rx.area(), ry.area()) {
            (Some(p), Some(q)) => excel::Area::new(
                p.first_row.min(q.first_row),
                p.first_col.min(q.first_col),
                p.last_row.max(q.last_row),
                p.last_col.max(q.last_col),
            ),
            _ => {
                println!("{name}: one side empty");
                continue;
            }
        };
        let (mut values, mut formulas, mut shown) = (0, 0, 0);
        for r in area.first_row..=area.last_row {
            for c in area.first_col..=area.last_col {
                let (vx, vy) = (rx.get(r, c), ry.get(r, c));
                let same_value = match (vx, vy) {
                    (excel::Value::Number(p), excel::Value::Number(q)) | (excel::Value::Date(p), excel::Value::Date(q)) => {
                        (p - q).abs() <= 1e-9 * p.abs().max(1.0)
                    }
                    _ => vx == vy,
                };
                let fx = rx.formula(r, c).map(excel::formula::to_display);
                let fy = ry.formula(r, c).map(excel::formula::to_display);
                if !same_value {
                    values += 1;
                }
                if fx != fy {
                    formulas += 1;
                }
                if (!same_value || fx != fy) && shown < 6 {
                    shown += 1;
                    println!("  {name}!{}: {vx:?} {fx:?} | {vy:?} {fy:?}", excel::cell::cell_name(r, c));
                }
            }
        }
        println!("{name}: {} cells, {values} values differ, {formulas} formulas differ", area.height() as usize * area.width() as usize);
    }
}
