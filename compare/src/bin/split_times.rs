//! Where the time goes for one file: opening it, then reading a sheet into a grid, for excel and
//! calamine. usage: cargo run --release -p excel-compare --bin split_times -- file [sheet]
use std::time::Instant;

use calamine::{Reader, open_workbook_auto};

fn med(mut v: Vec<f64>) -> f64 {
    v.sort_by(|a, b| a.partial_cmp(b).unwrap());
    v[v.len() / 2]
}

fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let path = &args[0];
    let sheet = args.get(1).map(String::as_str).unwrap_or("Data");
    let (mut eo, mut er, mut co, mut cr) = (vec![], vec![], vec![], vec![]);
    let mut cells = (0, 0);
    let runs: usize = std::env::var("RUNS").ok().and_then(|v| v.parse().ok()).unwrap_or(7);
    for _ in 0..runs {
        let t = Instant::now();
        let book = excel::Workbook::open(path).unwrap();
        eo.push(t.elapsed().as_secs_f64() * 1e3);
        let t = Instant::now();
        let r = book.range(sheet).unwrap();
        er.push(t.elapsed().as_secs_f64() * 1e3);
        cells.0 = r.cells().count();
        let t = Instant::now();
        let mut wb = open_workbook_auto(path).unwrap();
        co.push(t.elapsed().as_secs_f64() * 1e3);
        let t = Instant::now();
        let r = wb.worksheet_range(sheet).unwrap();
        cr.push(t.elapsed().as_secs_f64() * 1e3);
        cells.1 = r.used_cells().count();
    }
    println!("excel    open {:9.4} ms  range {:9.4} ms  cells {}", med(eo), med(er), cells.0);
    println!("calamine open {:9.4} ms  range {:9.4} ms  cells {}", med(co), med(cr), cells.1);
}
