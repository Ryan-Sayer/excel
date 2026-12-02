//! Reads every sheet of a workbook with xlcraft and with calamine, compares every cell, and times
//! both. usage: cargo run --release --example compare_calamine -- <workbook.xlsx> [more.xlsx …]

use std::time::Instant;

use calamine::{Data, Reader, Xlsx, open_workbook};

fn same(a: &xlcraft::Value<'_>, b: &Data) -> bool {
    use xlcraft::Value as V;
    match (a, b) {
        (V::Empty, Data::Empty) => true,
        (V::Text(x), Data::String(y)) => x == y,
        (V::Number(x), Data::Float(y)) => x == y,
        (V::Number(x), Data::Int(y)) => *x == *y as f64,
        (V::Date(x), Data::DateTime(y)) => *x == y.as_f64(),
        (V::Date(x), Data::Float(y)) => x == y,
        (V::Bool(x), Data::Bool(y)) => x == y,
        (V::Error(_), Data::Error(_)) => true,
        (V::Text(x), Data::DateTimeIso(y)) | (V::Text(x), Data::DurationIso(y)) => x == y,
        (V::Text(x), Data::Empty) => x.is_empty(),
        _ => false,
    }
}

fn main() {
    for path in std::env::args().skip(1) {
        println!("== {path}");
        let t = Instant::now();
        let book = xlcraft::Workbook::open(&path).expect("xlcraft opens it");
        let mut xl_ranges = Vec::new();
        for name in book.sheet_names() {
            xl_ranges.push((name.to_string(), book.range(name).expect("xlcraft reads the sheet")));
        }
        let xl_time = t.elapsed();

        let t = Instant::now();
        let mut cal: Xlsx<_> = open_workbook(&path).expect("calamine opens it");
        let mut cal_ranges = Vec::new();
        for name in cal.sheet_names() {
            cal_ranges.push((name.clone(), cal.worksheet_range(&name).expect("calamine reads the sheet")));
        }
        let cal_time = t.elapsed();

        let mut cells = 0usize;
        let mut differ = 0usize;
        for ((name, xr), (_, cr)) in xl_ranges.iter().zip(&cal_ranges) {
            let (r0, c0) = cr.start().unwrap_or((0, 0));
            let mut shown = 0;
            for (i, row) in cr.rows().enumerate() {
                for (j, value) in row.iter().enumerate() {
                    let (r, c) = (r0 + i as u32, (c0 + j as u32) as u16);
                    let mine = xr.get(r, c);
                    cells += 1;
                    if !same(&mine, value) {
                        differ += 1;
                        if shown < 5 {
                            println!("  {name}!{}: xlcraft {mine:?}, calamine {value:?}", xlcraft::cell::cell_name(r, c));
                            shown += 1;
                        }
                    }
                }
            }
            // cells xlcraft found outside calamine's range
            if let (Some(a), Some((cr0, cc0)), Some((cr1, cc1))) = (xr.area(), cr.start(), cr.end())
                && (a.first_row < cr0 || a.first_col < cc0 as u16 || a.last_row > cr1 || a.last_col > cc1 as u16)
            {
                println!("  {name}: xlcraft area {} vs calamine {:?}..{:?}", a.name(), cr.start(), cr.end());
            }
        }
        println!(
            "  {cells} cells compared, {differ} differ; xlcraft {:.0} ms, calamine {:.0} ms",
            xl_time.as_secs_f64() * 1e3,
            cal_time.as_secs_f64() * 1e3
        );
    }
}
