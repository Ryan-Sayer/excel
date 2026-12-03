//! Reads every `.xls` under the given folders with xlcraft and with calamine and compares every cell,
//! sheet names and the area each reader says a sheet covers. Password-protected files are counted and
//! skipped. usage: cargo run --release --example compare_xls -- <folder> [more folders …]

use std::collections::HashSet;
use std::path::{Path, PathBuf};
use std::time::{Duration, Instant};

use calamine::{Data, Reader, Xls, open_workbook_from_rs};

fn same(a: &xlcraft::Value<'_>, b: &Data) -> bool {
    use xlcraft::Value as V;
    match (a, b) {
        (V::Empty, Data::Empty) => true,
        (V::Text(x), Data::String(y)) => x == y,
        (V::Number(x), Data::Float(y)) => x == y,
        (V::Number(x), Data::Int(y)) => *x == *y as f64,
        (V::Date(x), Data::DateTime(y)) => *x == y.as_f64(),
        (V::Bool(x), Data::Bool(y)) => x == y,
        (V::Error(_), Data::Error(_)) => true,
        _ => false,
    }
}

fn walk(dir: &Path, out: &mut Vec<PathBuf>) {
    let Ok(entries) = std::fs::read_dir(dir) else { return };
    for e in entries.flatten() {
        let p = e.path();
        if p.is_dir() {
            walk(&p, out);
        } else if p.extension().is_some_and(|x| x.eq_ignore_ascii_case("xls")) {
            out.push(p);
        }
    }
}

fn main() {
    let mut paths = Vec::new();
    for dir in std::env::args().skip(1) {
        walk(Path::new(&dir), &mut paths);
    }
    let mut seen = HashSet::new();
    let (mut files, mut identical, mut locked, mut not_ole, mut cells) = (0, 0, 0, 0, 0usize);
    let (mut xl_time, mut cal_time) = (Duration::ZERO, Duration::ZERO);
    for path in paths {
        let bytes = std::fs::read(&path).expect("readable");
        if !bytes.starts_with(&[0xD0, 0xCF, 0x11, 0xE0]) {
            not_ole += 1;
            continue;
        }
        if !seen.insert(bytes.clone()) {
            continue;
        }
        let t = Instant::now();
        let book = match xlcraft::Workbook::from_bytes(bytes.clone()) {
            Ok(b) => b,
            Err(xlcraft::Error::Encrypted) => {
                locked += 1;
                continue;
            }
            Err(e) => {
                println!("XLCRAFT FAILED {}: {e}", path.display());
                continue;
            }
        };
        let mut xl = Vec::new();
        for s in book.sheets() {
            xl.push((s.name.clone(), book.range(&s.name).ok()));
        }
        xl_time += t.elapsed();

        let t = Instant::now();
        let mut cal: Xls<_> = match open_workbook_from_rs(std::io::Cursor::new(bytes)) {
            Ok(c) => c,
            Err(e) => {
                println!("calamine failed {}: {e} (xlcraft read it)", path.display());
                continue;
            }
        };
        let names = cal.sheet_names();
        let ranges: Vec<_> = names.iter().map(|n| cal.worksheet_range(n).ok()).collect();
        cal_time += t.elapsed();
        files += 1;

        let mut problems = Vec::new();
        let xl_names: Vec<&str> = xl.iter().map(|(n, _)| n.as_str()).collect();
        if xl_names != names.iter().map(String::as_str).collect::<Vec<_>>() {
            problems.push(format!("sheet names {xl_names:?} vs {names:?}"));
        }
        for ((name, xr), cr) in xl.iter().zip(&ranges) {
            let (Some(xr), Some(cr)) = (xr, cr) else {
                if xr.is_some() != cr.is_some() {
                    problems.push(format!("{name}: one reader could not read the sheet"));
                }
                continue;
            };
            let cal_area = cr.start().zip(cr.end());
            let xl_area = xr.area().map(|a| ((a.first_row, a.first_col as u32), (a.last_row, a.last_col as u32)));
            if cal_area != xl_area {
                problems.push(format!("{name}: area {xl_area:?} vs calamine {cal_area:?}"));
            }
            let (r0, c0) = cr.start().unwrap_or((0, 0));
            for (i, row) in cr.rows().enumerate() {
                for (j, value) in row.iter().enumerate() {
                    cells += 1;
                    let (r, c) = (r0 + i as u32, c0 + j as u32);
                    let mine = xr.get(r, c as u16);
                    if !same(&mine, value) && problems.len() < 8 {
                        problems.push(format!("{name}!R{}C{}: {mine:?} vs calamine {value:?}", r + 1, c + 1));
                    }
                }
            }
        }
        if problems.is_empty() {
            identical += 1;
        } else {
            println!("DIFFERS {}", path.display());
            for p in problems {
                println!("    {p}");
            }
        }
    }
    println!(
        "{files} workbooks compared, {identical} identical, {cells} cells; {locked} password-protected skipped, {not_ole} not binary .xls"
    );
    println!("xlcraft {:.2} s, calamine {:.2} s", xl_time.as_secs_f64(), cal_time.as_secs_f64());
}
