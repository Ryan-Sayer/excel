//! Times reading every sheet, several runs each, and prints the median. With no arguments it builds a
//! made-up workbook first. Run it on the old and new build back to back to check a change doesn't slow
//! reading. (`excel-compare`'s `bench_vs_calamine` times calamine on the same files too.)
//!
//! usage: cargo run --release --example bench_read -- [workbook.xlsx …]
//!
//! - `excel rows`: one thread, streaming every row (`Workbook::rows`).
//! - `excel range`: the whole sheet into a grid on every core (`Workbook::range`).

use std::time::{Duration, Instant};

use excel::write::{Format, Workbook as Writer};

const RUNS: usize = 7;

fn median(mut times: Vec<Duration>) -> f64 {
    times.sort();
    times[times.len() / 2].as_secs_f64() * 1e3
}

fn time(mut f: impl FnMut() -> usize) -> (f64, usize) {
    let mut cells = f(); // warm the file cache
    let times = (0..RUNS)
        .map(|_| {
            let t = Instant::now();
            cells = f();
            t.elapsed()
        })
        .collect();
    (median(times), cells)
}

fn made_up_workbook(path: &std::path::Path) -> excel::Result<()> {
    let mut book = Writer::new();
    let money = book.add_format(Format::new().num_format("#,##0.00"));
    let date = book.add_format(Format::new().num_format("yyyy-mm-dd"));
    let names = ["Acme", "Bayside Motors", "Cape Fish Co", "Durban Print", "East Rand Steel", "Fynbos Tea"];
    let id = book.add_sheet("Data")?;
    let sheet = book.sheet(id);
    for (c, h) in ["Id", "Customer", "Date", "Amount", "VAT", "Paid", "Note", "Score"].iter().enumerate() {
        sheet.write(0, c as u16, *h, None)?;
    }
    for r in 1..=300_000u32 {
        let n = f64::from(r);
        sheet.write(r, 0, n, None)?.write(r, 1, names[r as usize % names.len()], None)?.write(
            r,
            2,
            excel::write::CellValue::Date(45_000.0 + f64::from(r % 700)),
            Some(date),
        )?;
        sheet
            .write(r, 3, n * 1.37, Some(money))?
            .write(r, 4, n * 1.37 * 0.15, Some(money))?
            .write(r, 5, r % 3 == 0, None)?
            .write(r, 6, format!("note {}", r % 5000).as_str(), None)?
            .write(r, 7, (n * 7.0) % 101.0, None)?;
    }
    book.save(path)
}

fn main() {
    let mut paths: Vec<String> = std::env::args().skip(1).collect();
    if paths.is_empty() {
        let path = std::env::temp_dir().join("excel-bench-made-up.xlsx");
        if !path.exists() {
            made_up_workbook(&path).expect("builds the made-up workbook");
        }
        paths.push(path.to_string_lossy().into_owned());
    }
    for path in paths {
        println!("== {path}");
        let (rows_ms, cells) = time(|| {
            let book = excel::Workbook::open(&path).expect("excel opens it");
            let mut cells = 0;
            for name in book.sheet_names() {
                let Ok(mut rows) = book.rows(name) else { continue };
                while let Some(row) = rows.next_row().expect("excel reads the row") {
                    cells += row.cells().filter(|c| !c.value.is_empty()).count();
                }
            }
            cells
        });
        let (range_ms, _) = time(|| {
            let book = excel::Workbook::open(&path).expect("excel opens it");
            book.sheet_names().iter().filter_map(|n| book.range(n).ok()).map(|r| r.height() * r.width()).sum()
        });
        println!("  {cells} cells; median of {RUNS} runs");
        println!("  excel rows  (1 thread)  {rows_ms:8.1} ms");
        println!("  excel range (all cores) {range_ms:8.1} ms");
    }
}
