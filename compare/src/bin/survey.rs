//! Reads every workbook under a folder with excel and with calamine, compares every cell, and tries an
//! edit round trip on each `.xlsx`/`.xlsm` in memory. Nothing is written next to the workbooks: the
//! folder is only read. Per-file results go to the report file, which can name private files, so keep
//! it out of git.
//!
//! usage: cargo run --release -p excel-compare --bin survey -- <folder> <report.txt> [edited-copies-folder [how-many]]
//!
//! With an edited-copies folder, the first `how-many` (default 25) successful edits are saved there for
//! opening in Excel. Delete them when done.

use std::io::Write as _;
use std::panic::{AssertUnwindSafe, catch_unwind};
use std::path::{Path, PathBuf};
use std::time::{Duration, Instant};

use calamine::{Data, Reader, open_workbook_auto_from_rs};
use excel::{Editor, Value, Workbook};

fn same(a: &Value<'_>, b: &Data) -> bool {
    match (a, b) {
        (Value::Empty, Data::Empty) => true,
        (Value::Text(x), Data::String(y)) => x == y,
        (Value::Number(x), Data::Float(y)) => x == y,
        (Value::Number(x), Data::Int(y)) => *x == *y as f64,
        (Value::Date(x), Data::DateTime(y)) => *x == y.as_f64(),
        (Value::Date(x), Data::Float(y)) => x == y,
        (Value::Number(x), Data::DateTime(y)) => *x == y.as_f64(),
        (Value::Bool(x), Data::Bool(y)) => x == y,
        (Value::Error(_), Data::Error(_)) => true,
        (Value::Text(x), Data::DateTimeIso(y)) | (Value::Text(x), Data::DurationIso(y)) => x == y,
        (Value::Text(x), Data::Empty) => x.is_empty(),
        _ => false,
    }
}

fn kind(v: &Value<'_>) -> &'static str {
    match v {
        Value::Empty => "empty",
        Value::Number(_) => "number",
        Value::Date(_) => "date",
        Value::Text(_) => "text",
        Value::Bool(_) => "bool",
        Value::Error(_) => "error",
    }
}

fn data_kind(d: &Data) -> &'static str {
    match d {
        Data::Empty => "empty",
        Data::Float(_) | Data::Int(_) => "number",
        Data::DateTime(_) => "date",
        Data::String(_) => "text",
        Data::Bool(_) => "bool",
        Data::Error(_) => "error",
        Data::DateTimeIso(_) | Data::DurationIso(_) => "iso",
    }
}

/// Each worksheet's name and its filled cells as (row, column, kind:text).
type Fingerprint = Vec<(String, Vec<(u32, u16, String)>)>;

#[derive(Default)]
struct Totals {
    files: usize,
    excel_failed: usize,
    excel_panicked: usize,
    encrypted: usize,
    calamine_failed: usize,
    both_read: usize,
    cells: usize,
    differ_files: usize,
    differ_cells: usize,
    excel_time: Duration,
    calamine_time: Duration,
    edits_tried: usize,
    edits_ok: usize,
    edits_refused: usize,
    edits_broke: usize,
    edits_panicked: usize,
}

fn walk(dir: &Path, out: &mut Vec<PathBuf>) {
    let Ok(entries) = std::fs::read_dir(dir) else { return };
    for e in entries.flatten() {
        let p = e.path();
        if p.is_dir() {
            walk(&p, out);
        } else if let Some(ext) = p.extension().and_then(|e| e.to_str()) {
            let name = p.file_name().and_then(|n| n.to_str()).unwrap_or("");
            if ["xlsx", "xlsm", "xls"].contains(&ext.to_ascii_lowercase().as_str()) && !name.starts_with("~$") {
                out.push(p);
            }
        }
    }
}

fn panic_text(e: Box<dyn std::any::Any + Send>) -> String {
    e.downcast_ref::<&str>().map(|s| s.to_string()).or_else(|| e.downcast_ref::<String>().cloned()).unwrap_or_default()
}

fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let (Some(folder), Some(report)) = (args.first(), args.get(1)) else {
        eprintln!("usage: survey <folder> <report.txt> [edited-copies-folder [how-many]]");
        std::process::exit(2);
    };
    let copies = args.get(2).map(PathBuf::from);
    let keep: usize = args.get(3).and_then(|n| n.parse().ok()).unwrap_or(25);
    std::panic::set_hook(Box::new(|_| {})); // panics are caught and reported per file
    let mut files = Vec::new();
    walk(Path::new(folder), &mut files);
    files.sort();
    let mut log = std::io::BufWriter::new(std::fs::File::create(report).expect("creates the report"));
    let mut t = Totals::default();
    let mut kept = 0usize;
    for (i, path) in files.iter().enumerate() {
        if i % 250 == 0 {
            eprintln!("{i}/{}", files.len());
        }
        t.files += 1;
        let Ok(bytes) = std::fs::read(path) else {
            writeln!(log, "UNREADABLE\t{}", path.display()).ok();
            continue;
        };
        let shown = path.display();

        // excel
        let start = Instant::now();
        let read = catch_unwind(AssertUnwindSafe(|| -> excel::Result<Fingerprint> {
            let book = Workbook::from_bytes(bytes.clone())?;
            let mut sheets = Vec::new();
            for s in book.sheets().iter().filter(|s| s.is_worksheet()) {
                let range = book.range(&s.name)?;
                // Keep a light fingerprint of every cell: position, kind and text.
                let cells = range.cells().map(|(r, c, v)| (r, c, format!("{}:{}", kind(&v), v.to_text()))).collect();
                sheets.push((s.name.clone(), cells));
            }
            Ok(sheets)
        }));
        t.excel_time += start.elapsed();
        let mine = match read {
            Ok(Ok(sheets)) => Some(sheets),
            Ok(Err(excel::Error::Encrypted)) => {
                t.encrypted += 1;
                writeln!(log, "ENCRYPTED\t{shown}").ok();
                continue;
            }
            Ok(Err(e)) => {
                t.excel_failed += 1;
                writeln!(log, "EXCEL_ERROR\t{shown}\t{e}").ok();
                None
            }
            Err(p) => {
                t.excel_panicked += 1;
                writeln!(log, "EXCEL_PANIC\t{shown}\t{}", panic_text(p)).ok();
                None
            }
        };

        // calamine, compared cell by cell
        let start = Instant::now();
        let theirs = catch_unwind(AssertUnwindSafe(|| {
            let mut book = open_workbook_auto_from_rs(std::io::Cursor::new(bytes.clone())).ok()?;
            let names = book.sheet_names();
            Some(names.iter().filter_map(|n| book.worksheet_range(n).ok().map(|r| (n.clone(), r))).collect::<Vec<_>>())
        }));
        t.calamine_time += start.elapsed();
        let Ok(Some(theirs)) = theirs else {
            t.calamine_failed += 1;
            writeln!(log, "CALAMINE_FAILED\t{shown}").ok();
            continue;
        };
        if mine.is_some() {
            t.both_read += 1;
            let book = Workbook::from_bytes(bytes.clone()).expect("read a moment ago");
            let mut differ = 0usize;
            let mut examples = Vec::new();
            for (name, cr) in &theirs {
                let Ok(xr) = book.range(name) else { continue };
                let (r0, c0) = cr.start().unwrap_or((0, 0));
                for (ri, row) in cr.rows().enumerate() {
                    for (ci, value) in row.iter().enumerate() {
                        let (r, c) = (r0 + ri as u32, (c0 + ci as u32) as u16);
                        let v = xr.get(r, c);
                        t.cells += 1;
                        if !same(&v, value) {
                            differ += 1;
                            if examples.len() < 3 {
                                examples.push(format!(
                                    "{name}!{} excel {} / calamine {}",
                                    excel::cell::cell_name(r, c),
                                    kind(&v),
                                    data_kind(value)
                                ));
                            }
                        }
                    }
                }
            }
            if differ > 0 {
                t.differ_files += 1;
                t.differ_cells += differ;
                writeln!(log, "DIFFER\t{shown}\t{differ} cells\t{}", examples.join("; ")).ok();
            }
        }

        // An edit round trip, in memory only.
        let is_xls = path.extension().is_some_and(|e| e.eq_ignore_ascii_case("xls"));
        let Some(sheets) = mine else { continue };
        if is_xls {
            continue;
        }
        let Some((sheet, cells)) = sheets.iter().find(|(_, c)| !c.is_empty()) else { continue };
        t.edits_tried += 1;
        let last_row = cells.iter().map(|c| c.0).max().unwrap_or(0);
        let edited = catch_unwind(AssertUnwindSafe(|| -> excel::Result<Vec<u8>> {
            let mut ed = Editor::from_bytes(bytes.clone())?;
            ed.set_cell(sheet, last_row + 2, 0, "survey edit")?;
            ed.set_cell(sheet, last_row + 2, 1, 1234.5)?;
            ed.to_bytes()
        }));
        match edited {
            Ok(Ok(out)) => {
                // Everything else must read back exactly as before, and the new cells as written.
                let check = catch_unwind(AssertUnwindSafe(|| -> Result<(), String> {
                    let book = Workbook::from_bytes(out.clone()).map_err(|e| format!("reopen: {e}"))?;
                    for (name, before) in &sheets {
                        let range = book.range(name).map_err(|e| format!("{name}: {e}"))?;
                        let after: Vec<(u32, u16, String)> = range
                            .cells()
                            .filter(|(r, _, _)| !(name == sheet && *r == last_row + 2))
                            .map(|(r, c, v)| (r, c, format!("{}:{}", kind(&v), v.to_text())))
                            .collect();
                        if &after != before {
                            let at = before.iter().zip(&after).position(|(a, b)| a != b).unwrap_or(before.len().min(after.len()));
                            return Err(format!("{name}: cells changed (first difference at entry {at})"));
                        }
                    }
                    let range = book.range(sheet).map_err(|e| e.to_string())?;
                    if range.get(last_row + 2, 0) != Value::Text("survey edit") || range.get(last_row + 2, 1) != Value::Number(1234.5) {
                        return Err("the new cells didn't read back".into());
                    }
                    Ok(())
                }));
                match check {
                    Ok(Ok(())) => {
                        t.edits_ok += 1;
                        if let Some(dir) = &copies
                            && kept < keep
                        {
                            kept += 1;
                            std::fs::create_dir_all(dir).ok();
                            std::fs::write(dir.join(format!("edited-{kept:03}.xlsx")), &out).ok();
                            writeln!(log, "KEPT\tedited-{kept:03}.xlsx\t{shown}").ok();
                        }
                    }
                    Ok(Err(e)) => {
                        t.edits_broke += 1;
                        writeln!(log, "EDIT_BROKE\t{shown}\t{e}").ok();
                    }
                    Err(p) => {
                        t.edits_panicked += 1;
                        writeln!(log, "EDIT_CHECK_PANIC\t{shown}\t{}", panic_text(p)).ok();
                    }
                }
            }
            Ok(Err(e)) => {
                t.edits_refused += 1;
                writeln!(log, "EDIT_REFUSED\t{shown}\t{e}").ok();
            }
            Err(p) => {
                t.edits_panicked += 1;
                writeln!(log, "EDIT_PANIC\t{shown}\t{}", panic_text(p)).ok();
            }
        }
    }
    let summary = format!(
        "files {}\nencrypted {}\nexcel errors {}\nexcel panics {}\ncalamine failed {}\nread by both {}\ncells compared {}\nfiles that differ {} ({} cells)\nexcel read time {:.1} s, calamine {:.1} s\nedits tried {}, ok {}, refused {}, broke {}, panicked {}\n",
        t.files,
        t.encrypted,
        t.excel_failed,
        t.excel_panicked,
        t.calamine_failed,
        t.both_read,
        t.cells,
        t.differ_files,
        t.differ_cells,
        t.excel_time.as_secs_f64(),
        t.calamine_time.as_secs_f64(),
        t.edits_tried,
        t.edits_ok,
        t.edits_refused,
        t.edits_broke,
        t.edits_panicked
    );
    writeln!(log, "\n{summary}").ok();
    print!("{summary}");
}
