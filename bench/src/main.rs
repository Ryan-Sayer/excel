//! Times excel next to the related crates on made-up workbooks, and measures each one's peak memory.
//!
//! usage: cargo run --release                  (everything)
//!        cargo run --release -- grid stream   (only these jobs)
//!        cargo run --release -- --only excel  (only one crate)
//!
//! Every measurement runs in a process of its own, and the crates take turns (three rounds), so a busy
//! moment on the machine doesn't land on one of them. A time is the median within a process, then the
//! best of the rounds. Peak memory is what the crate asked the allocator for, measured apart from the
//! times. Every job also counts what it read; a crate that reads a different number is marked.
//!
//! The files to read are written by rust_xlsxwriter, not by excel (except `ours`), so excel gets no
//! help from the way its own files are laid out.

use std::alloc::{GlobalAlloc, Layout, System};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, AtomicUsize, Ordering::Relaxed};
use std::time::Instant;

#[cfg(feature = "rivals")]
use calamine::{DataRef, Reader, ReaderRef};

struct Counting;
static ON: AtomicBool = AtomicBool::new(false);
static NOW: AtomicUsize = AtomicUsize::new(0);
static PEAK: AtomicUsize = AtomicUsize::new(0);

fn grew(n: usize) {
    let now = NOW.fetch_add(n, Relaxed) + n;
    PEAK.fetch_max(now, Relaxed);
}

// SAFETY: every call goes straight to the system allocator; only counters are added.
unsafe impl GlobalAlloc for Counting {
    unsafe fn alloc(&self, l: Layout) -> *mut u8 {
        if ON.load(Relaxed) {
            grew(l.size());
        }
        unsafe { System.alloc(l) }
    }
    unsafe fn alloc_zeroed(&self, l: Layout) -> *mut u8 {
        if ON.load(Relaxed) {
            grew(l.size());
        }
        unsafe { System.alloc_zeroed(l) }
    }
    unsafe fn dealloc(&self, p: *mut u8, l: Layout) {
        if ON.load(Relaxed) {
            NOW.fetch_sub(l.size(), Relaxed);
        }
        unsafe { System.dealloc(p, l) }
    }
    unsafe fn realloc(&self, p: *mut u8, l: Layout, n: usize) -> *mut u8 {
        if ON.load(Relaxed) {
            grew(n);
            NOW.fetch_sub(l.size(), Relaxed);
        }
        unsafe { System.realloc(p, l, n) }
    }
}

#[global_allocator]
static ALLOC: Counting = Counting;

const NAMES: [&str; 6] = ["Acme", "Bayside Motors", "Cape Fish Co", "Durban Print", "East Rand Steel", "Fynbos Tea"];
const BIG: u32 = 125_000;

/// A job: its name, the file it reads (if any), and the crates that can do it.
const JOBS: &[(&str, &str, &str, &[&str])] = &[
    ("grid", "mixed", "read a whole sheet, 1M mixed cells", &["excel", "calamine", "office_oxide", "umya"]),
    ("stream", "mixed", "stream the same sheet, one thread", &["excel", "calamine"]),
    ("grid-text", "text", "read a whole sheet, 400k cells of mostly distinct text", &["excel", "calamine", "office_oxide", "umya"]),
    ("grid-ours", "ours", "read the 1M cells as written by excel", &["excel", "calamine", "office_oxide", "umya"]),
    ("open", "text", "open the text workbook and list its sheets", &["excel", "calamine"]),
    ("block", "mixed", "read only A1:H1000 of the 1M-cell sheet", &["excel", "calamine"]),
    ("small", "small", "open and read a 100-row workbook", &["excel", "calamine", "office_oxide", "umya"]),
    ("sheets", "sheets", "read all 40 sheets of 1,000 rows", &["excel", "calamine", "office_oxide", "umya"]),
    ("write", "", "write 1M mixed cells", &["excel", "rust_xlsxwriter", "umya"]),
    ("write-small", "", "write a 100-row workbook", &["excel", "rust_xlsxwriter", "umya"]),
    ("edit", "mixed", "change one cell in the 1M-cell workbook and save", &["excel", "umya"]),
];

fn dir() -> PathBuf {
    std::env::temp_dir().join("excel-bench-files")
}

fn file(name: &str) -> PathBuf {
    dir().join(format!("{name}.xlsx"))
}

/// The cells of row `r` of the mixed sheet.
fn row(r: u32) -> (f64, &'static str, f64, f64, f64, bool, String, f64) {
    let n = f64::from(r);
    (
        n,
        NAMES[r as usize % 6],
        45_000.0 + f64::from(r % 700),
        n * 1.37,
        n * 1.37 * 0.15,
        r % 3 == 0,
        format!("note {}", r % 5000),
        (n * 7.0) % 101.0,
    )
}

fn rxw(rows: u32, sheets: u32) -> Vec<u8> {
    use rust_xlsxwriter::{Format, Workbook};
    let mut book = Workbook::new();
    let money = Format::new().set_num_format("#,##0.00");
    let date = Format::new().set_num_format("yyyy-mm-dd");
    for _ in 0..sheets {
        let s = book.add_worksheet();
        for r in 0..rows {
            let (a, b, c, d, e, f, g, h) = row(r);
            s.write_number(r, 0, a).unwrap();
            s.write_string(r, 1, b).unwrap();
            s.write_number_with_format(r, 2, c, &date).unwrap();
            s.write_number_with_format(r, 3, d, &money).unwrap();
            s.write_number_with_format(r, 4, e, &money).unwrap();
            s.write_boolean(r, 5, f).unwrap();
            s.write_string(r, 6, g).unwrap();
            s.write_number(r, 7, h).unwrap();
        }
    }
    book.save_to_buffer().unwrap()
}

fn ours(rows: u32) -> Vec<u8> {
    use excel::write::{CellValue, Format, Workbook};
    let mut book = Workbook::new();
    let money = book.add_format(Format::new().num_format("#,##0.00"));
    let date = book.add_format(Format::new().num_format("yyyy-mm-dd"));
    let id = book.add_sheet("Sheet1").unwrap();
    let s = book.sheet(id);
    for r in 0..rows {
        let (a, b, c, d, e, f, g, h) = row(r);
        s.write(r, 0, a, None).unwrap();
        s.write(r, 1, b, None).unwrap();
        s.write(r, 2, CellValue::Date(c), Some(date)).unwrap();
        s.write(r, 3, d, Some(money)).unwrap();
        s.write(r, 4, e, Some(money)).unwrap();
        s.write(r, 5, f, None).unwrap();
        s.write(r, 6, g.as_str(), None).unwrap();
        s.write(r, 7, h, None).unwrap();
    }
    book.to_bytes().unwrap()
}

#[cfg(feature = "rivals")]
fn umya(rows: u32) -> Vec<u8> {
    let mut book = umya_spreadsheet::new_file();
    let s = book.sheet_mut(0).unwrap();
    for r in 0..rows {
        let (a, b, c, d, e, f, g, h) = row(r);
        s.cell_mut((1, r + 1)).set_value_number(a);
        s.cell_mut((2, r + 1)).set_value_string(b);
        s.cell_mut((3, r + 1)).set_value_number(c);
        s.style_mut((3, r + 1)).number_format_mut().set_format_code("yyyy-mm-dd");
        s.cell_mut((4, r + 1)).set_value_number(d);
        s.style_mut((4, r + 1)).number_format_mut().set_format_code("#,##0.00");
        s.cell_mut((5, r + 1)).set_value_number(e);
        s.style_mut((5, r + 1)).number_format_mut().set_format_code("#,##0.00");
        s.cell_mut((6, r + 1)).set_value_bool(f);
        s.cell_mut((7, r + 1)).set_value_string(g);
        s.cell_mut((8, r + 1)).set_value_number(h);
    }
    let mut out = std::io::Cursor::new(Vec::new());
    umya_spreadsheet::writer::xlsx::write_writer(&book, &mut out).unwrap();
    out.into_inner()
}

fn make_files() {
    std::fs::create_dir_all(dir()).unwrap();
    let make = |name: &str, f: &dyn Fn() -> Vec<u8>| {
        if !file(name).exists() {
            std::fs::write(file(name), f()).unwrap();
        }
    };
    make("mixed", &|| rxw(BIG, 1));
    make("small", &|| rxw(100, 1));
    make("sheets", &|| rxw(1000, 40));
    make("ours", &|| ours(BIG));
    make("text", &|| {
        let mut book = rust_xlsxwriter::Workbook::new();
        let s = book.add_worksheet();
        for r in 0..100_000u32 {
            s.write_string(r, 0, format!("Client {r} & Sons (Pty) Ltd")).unwrap();
            s.write_string(r, 1, format!("client{}@example.com", r * 7 % 99_991)).unwrap();
            s.write_string(r, 2, format!("{} Long Street, Caf\u{e9} Square, Cape Town", r % 60_000)).unwrap();
            s.write_string(r, 3, NAMES[r as usize % 6]).unwrap();
        }
        book.save_to_buffer().unwrap()
    });
}

#[cfg(feature = "rivals")]
fn count_ref(v: &DataRef<'_>) -> usize {
    usize::from(!matches!(v, DataRef::Empty))
}

/// Does a job once with one crate; gives a count of what it read or wrote.
fn run(lib: &str, job: &str, path: &Path) -> usize {
    match (lib, job) {
        ("excel", "stream") => {
            let book = excel::Workbook::open(path).unwrap();
            let mut rows = book.rows(&book.sheets()[0].name).unwrap();
            let mut n = 0;
            while let Some(row) = rows.next_row().unwrap() {
                n += row.cells().filter(|c| c.value != excel::Value::Empty).count();
            }
            n
        }
        ("excel", "block") => {
            let book = excel::Workbook::open(path).unwrap();
            book.range_in(&book.sheets()[0].name, excel::Area::new(0, 0, 999, 7)).unwrap().cells().count()
        }
        ("excel", "open") => excel::Workbook::open(path).unwrap().sheet_names().len(),
        ("excel", "edit") => {
            let mut e = excel::Editor::open(path).unwrap();
            e.set_cell("Sheet1", 500, 3, 42.0).unwrap();
            usize::from(e.to_bytes().unwrap().len() > 1000)
        }
        ("excel", "write") => usize::from(ours(BIG).len() > 1000),
        ("excel", "write-small") => usize::from(ours(100).len() > 1000),
        ("excel", _) => {
            let book = excel::Workbook::open(path).unwrap();
            book.sheets().iter().map(|s| book.range(&s.name).unwrap().cells().count()).sum()
        }
        #[cfg(feature = "rivals")]
        ("calamine", "stream" | "block") => {
            let mut book: calamine::Xlsx<_> = calamine::open_workbook(path).unwrap();
            let mut cells = book.worksheet_cells_reader("Sheet1").unwrap();
            let mut n = 0;
            while let Some(c) = cells.next_cell().unwrap() {
                if job == "block" && c.get_position().0 > 999 {
                    break;
                }
                n += count_ref(c.get_value());
            }
            n
        }
        #[cfg(feature = "rivals")]
        ("calamine", "open") => {
            let book: calamine::Xlsx<_> = calamine::open_workbook(path).unwrap();
            book.sheet_names().len()
        }
        #[cfg(feature = "rivals")]
        ("calamine", _) => {
            let mut book: calamine::Xlsx<_> = calamine::open_workbook(path).unwrap();
            let names = book.sheet_names();
            names.iter().map(|s| book.worksheet_range_ref(s).unwrap().used_cells().map(|c| count_ref(c.2)).sum::<usize>()).sum()
        }
        #[cfg(feature = "rivals")]
        ("office_oxide", _) => {
            use office_oxide::xlsx::{XlsxDocument, cell::CellValue};
            let book = XlsxDocument::open(path).unwrap();
            let cells = book.worksheets.iter().flat_map(|w| &w.rows).flat_map(|r| &r.cells);
            cells.filter(|c| !matches!(c.value, CellValue::Empty)).count()
        }
        #[cfg(feature = "rivals")]
        ("umya", "edit") => {
            let mut book = umya_spreadsheet::reader::xlsx::read(path).unwrap();
            book.sheet_mut(0).unwrap().cell_mut((4, 501)).set_value_number(42.0);
            let mut out = std::io::Cursor::new(Vec::new());
            umya_spreadsheet::writer::xlsx::write_writer(&book, &mut out).unwrap();
            usize::from(out.into_inner().len() > 1000)
        }
        #[cfg(feature = "rivals")]
        ("umya", "write") => usize::from(umya(BIG).len() > 1000),
        #[cfg(feature = "rivals")]
        ("umya", "write-small") => usize::from(umya(100).len() > 1000),
        #[cfg(feature = "rivals")]
        ("umya", _) => {
            let book = umya_spreadsheet::reader::xlsx::read(path).unwrap();
            book.sheet_collection().iter().map(|s| s.cells().iter().filter(|c| !c.value().is_empty()).count()).sum()
        }
        ("rust_xlsxwriter", "write") => usize::from(rxw(BIG, 1).len() > 1000),
        ("rust_xlsxwriter", "write-small") => usize::from(rxw(100, 1).len() > 1000),
        _ => unreachable!("{lib} {job}"),
    }
}

/// One measurement, in this process: prints `median_ms peak_bytes count`.
fn child(lib: &str, job: &str, name: &str, memory: bool) {
    let path = file(name);
    if memory {
        ON.store(true, Relaxed);
        let n = run(lib, job, &path);
        println!("0 {} {n}", PEAK.load(Relaxed));
        return;
    }
    let started = Instant::now();
    let n = run(lib, job, &path); // warm up
    let mut times = Vec::new();
    while times.len() < 3 || (started.elapsed().as_millis() < 500 && times.len() < 2000) {
        let t = Instant::now();
        let again = run(lib, job, &path);
        times.push(t.elapsed().as_secs_f64() * 1e3);
        assert_eq!(n, again);
    }
    times.sort_by(f64::total_cmp);
    println!("{} 0 {n}", times[times.len() / 2]);
}

fn spawn(args: &[&str]) -> (f64, usize, usize) {
    let out = std::process::Command::new(std::env::current_exe().unwrap()).arg("--child").args(args).output().unwrap();
    let text = String::from_utf8_lossy(&out.stdout);
    let v: Vec<&str> = text.split_whitespace().collect();
    if v.len() != 3 {
        eprintln!("{args:?} failed: {}", String::from_utf8_lossy(&out.stderr));
        return (f64::NAN, 0, 0);
    }
    (v[0].parse().unwrap(), v[1].parse().unwrap(), v[2].parse().unwrap())
}

fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let args: Vec<&str> = args.iter().map(String::as_str).collect();
    if let ["--child", lib, job, name, memory] = args[..] {
        return child(lib, job, name, memory == "mem");
    }
    let only = args.iter().position(|a| *a == "--only").map(|i| args[i + 1]);
    let wanted: Vec<&str> = args.iter().copied().take_while(|a| *a != "--only").collect();
    make_files();
    for (job, name, what, libs) in JOBS {
        if !wanted.is_empty() && !wanted.contains(job) {
            continue;
        }
        let libs: Vec<&str> = libs.iter().copied().filter(|l| only.is_none_or(|o| o == *l)).collect();
        println!("\n{job}: {what}");
        let mut best = vec![f64::INFINITY; libs.len()];
        for _ in 0..3 {
            for (i, lib) in libs.iter().enumerate() {
                best[i] = best[i].min(spawn(&[lib, job, name, "time"]).0);
            }
        }
        let first = spawn(&[libs[0], job, name, "mem"]);
        for (i, lib) in libs.iter().enumerate() {
            let (_, peak, n) = if i == 0 { first } else { spawn(&[lib, job, name, "mem"]) };
            let note = if n == first.2 { String::new() } else { format!("  (counted {n}, not {})", first.2) };
            println!("  {lib:<16}{:>10.3} ms {:>7.1}x {:>9.2} MB{note}", best[i], best[i] / best[0], peak as f64 / 1e6);
        }
    }
}
