//! Times building and saving a big made-up workbook (300,000 rows, 8 columns) in memory, several
//! runs, and prints the median.
//!
//! usage: cargo run --release --example bench_write

use std::time::{Duration, Instant};

use excel::write::{CellValue, Format, Workbook};

const RUNS: usize = 5;

fn build() -> usize {
    let mut book = Workbook::new();
    let money = book.add_format(Format::new().num_format("#,##0.00"));
    let date = book.add_format(Format::new().num_format("yyyy-mm-dd"));
    let names = ["Acme", "Bayside Motors", "Cape Fish Co", "Durban Print", "East Rand Steel", "Fynbos Tea"];
    let id = book.add_sheet("Data").expect("adds the sheet");
    let s = book.sheet(id);
    for (c, h) in ["Id", "Customer", "Date", "Amount", "VAT", "Paid", "Note", "Score"].iter().enumerate() {
        s.write(0, c as u16, *h, None).expect("writes");
    }
    let mut note = String::new();
    for r in 1..=300_000u32 {
        let n = f64::from(r);
        note.clear();
        note.push_str("note ");
        note.push_str(&(r % 5000).to_string());
        s.write(r, 0, n, None).expect("writes");
        s.write(r, 1, names[r as usize % names.len()], None).expect("writes");
        s.write(r, 2, CellValue::Date(45_000.0 + f64::from(r % 700)), Some(date)).expect("writes");
        s.write(r, 3, n * 1.37, Some(money)).expect("writes");
        s.write(r, 4, n * 1.37 * 0.15, Some(money)).expect("writes");
        s.write(r, 5, r % 3 == 0, None).expect("writes");
        s.write(r, 6, note.as_str(), None).expect("writes");
        s.write(r, 7, (n * 7.0) % 101.0, None).expect("writes");
    }
    book.to_bytes().expect("saves").len()
}

fn main() {
    let mut size = build(); // warm up
    let mut times: Vec<Duration> = (0..RUNS)
        .map(|_| {
            let t = Instant::now();
            size = build();
            t.elapsed()
        })
        .collect();
    times.sort();
    println!("build + save 2.4M cells: {:.0} ms (median of {RUNS}), {} bytes", times[RUNS / 2].as_secs_f64() * 1e3, size);
}
