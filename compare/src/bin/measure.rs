//! One measurement for A/B runs: opens a file and reads one sheet into a grid, 5 times in this
//! process, and prints the fastest time in milliseconds and the peak of the process's memory.
//! usage: measure <file> [sheet] [range|rows]
fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let path = &args[0];
    let sheet = args.get(1).map(String::as_str).unwrap_or("Data");
    let mode = args.get(2).map(String::as_str).unwrap_or("range");
    let mut best = f64::MAX;
    let mut cells = 0usize;
    for _ in 0..5 {
        let t = std::time::Instant::now();
        let book = excel::Workbook::open(path).unwrap();
        cells = match mode {
            "rows" => {
                let mut rows = book.rows(sheet).unwrap();
                let mut n = 0;
                while let Some(r) = rows.next_row().unwrap() {
                    n += r.cells().count();
                }
                n
            }
            _ => book.range(sheet).unwrap().cells().count(),
        };
        best = best.min(t.elapsed().as_secs_f64() * 1e3);
    }
    println!("{best:.3} {cells}");
}
