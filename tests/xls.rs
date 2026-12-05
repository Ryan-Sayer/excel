//! Excel 97–2003 (`.xls`) reading, against workbooks built record by record here: every kind of cell,
//! text cut across CONTINUE records, dates, a chart sheet, and both the regular and the mini stream.

use excel::{Value, Workbook};

fn rec(kind: u16, body: &[u8]) -> Vec<u8> {
    let mut out = kind.to_le_bytes().to_vec();
    out.extend((body.len() as u16).to_le_bytes());
    out.extend(body);
    out
}

fn cell(row: u16, col: u16, xf: u16) -> Vec<u8> {
    [row.to_le_bytes(), col.to_le_bytes(), xf.to_le_bytes()].concat()
}

/// An `XLUnicodeString` in one-byte characters.
fn ustr(s: &str) -> Vec<u8> {
    let mut out = (s.len() as u16).to_le_bytes().to_vec();
    out.push(0);
    out.extend(s.bytes());
    out
}

fn bof(kind: u16) -> Vec<u8> {
    rec(0x0809, &[0x0600u16.to_le_bytes(), kind.to_le_bytes(), [0, 0], [0, 0], [0, 0], [0, 0], [0, 0], [0, 0]].concat())
}

/// A BIFF8 workbook stream: one worksheet of every cell kind and one chart sheet.
fn workbook_stream(date1904: bool, padding: usize) -> Vec<u8> {
    // Shared strings: "Policy", then "Δelta-Kommissie" written two bytes a character and cut by a
    // CONTINUE after "Δel" (the CONTINUE restates the width).
    let mut sst = Vec::new();
    sst.extend(3u32.to_le_bytes());
    sst.extend(2u32.to_le_bytes());
    sst.extend(ustr("Policy"));
    let wide: Vec<u16> = "Δelta-Kommissie".encode_utf16().collect();
    sst.extend((wide.len() as u16).to_le_bytes());
    sst.push(1);
    for u in &wide[..3] {
        sst.extend(u.to_le_bytes());
    }
    let mut cont = vec![1u8];
    for u in &wide[3..] {
        cont.extend(u.to_le_bytes());
    }

    let mut globals = bof(0x0005);
    globals.extend(rec(0x0022, &u16::from(date1904).to_le_bytes()));
    globals.extend(rec(0x041E, &[164u16.to_le_bytes().to_vec(), ustr("dd/mm/yyyy")].concat()));
    for ifmt in [0u16, 164, 14, 4] {
        let mut xf = vec![0u8; 20];
        xf[2..4].copy_from_slice(&ifmt.to_le_bytes());
        globals.extend(rec(0x00E0, &xf));
    }
    let sheet_at = globals.len() + 2; // patched below
    let bound = |offset: u32, kind: u8, name: &str| {
        let mut b = offset.to_le_bytes().to_vec();
        b.push(0);
        b.push(kind);
        b.push(name.len() as u8);
        b.push(0);
        b.extend(name.bytes());
        rec(0x0085, &b)
    };
    let _ = sheet_at;
    let first_bound = globals.len();
    globals.extend(bound(0, 0, "Ledger"));
    globals.extend(bound(0, 2, "Chart1"));
    globals.extend(rec(0x00FC, &sst));
    globals.extend(rec(0x003C, &cont));
    if padding > 0 {
        // An unknown record, skipped by the reader, to push the stream past the mini stream cutoff.
        globals.extend(rec(0x00FF, &vec![0u8; padding]));
    }
    globals.extend(rec(0x000A, &[]));

    let sheet_offset = globals.len() as u32;
    globals[first_bound + 4..first_bound + 8].copy_from_slice(&sheet_offset.to_le_bytes());

    let mut sheet = bof(0x0010);
    sheet.extend(rec(0x00FD, &[cell(0, 0, 0), 0u32.to_le_bytes().to_vec()].concat()));
    sheet.extend(rec(0x00FD, &[cell(0, 1, 0), 1u32.to_le_bytes().to_vec()].concat()));
    sheet.extend(rec(0x0203, &[cell(1, 0, 3), 1234.56f64.to_le_bytes().to_vec()].concat()));
    sheet.extend(rec(0x027E, &[cell(1, 1, 0), ((-42i32 << 2) as u32 | 2).to_le_bytes().to_vec()].concat()));
    sheet.extend(rec(0x027E, &[cell(1, 2, 0), ((1999i32 << 2) as u32 | 3).to_le_bytes().to_vec()].concat()));
    // MULRK: row 2, columns 0..=1, a date (style 1) and a built-in date (style 2).
    let mut mulrk = [2u16.to_le_bytes(), 0u16.to_le_bytes()].concat();
    for (xf, n) in [(1u16, 45_000i32), (2, 45_001)] {
        mulrk.extend(xf.to_le_bytes());
        mulrk.extend(((n << 2) as u32 | 2).to_le_bytes());
    }
    mulrk.extend(1u16.to_le_bytes());
    sheet.extend(rec(0x00BD, &mulrk));
    sheet.extend(rec(0x0204, &[cell(3, 0, 0), ustr("inline label")].concat()));
    sheet.extend(rec(0x0205, &[cell(3, 1, 0), vec![1, 0]].concat()));
    sheet.extend(rec(0x0205, &[cell(3, 2, 0), vec![0x2A, 1]].concat()));
    // Blank cells hold nothing.
    sheet.extend(rec(0x0201, &cell(3, 5, 0)));
    // A formula with a number result, and one with a text result carried in the STRING after it.
    sheet.extend(rec(0x0006, &[cell(4, 0, 0), 7.5f64.to_le_bytes().to_vec(), vec![0; 6]].concat()));
    sheet.extend(rec(0x0006, &[cell(4, 1, 0), vec![0, 0, 0, 0, 0, 0, 0xFF, 0xFF], vec![0; 6]].concat()));
    sheet.extend(rec(0x0207, &ustr("from a formula")));
    // Two merged areas: A6:C6 and B8:B9.
    let merges: Vec<u16> = vec![2, 5, 5, 0, 2, 7, 8, 1, 1];
    sheet.extend(rec(0x00E5, &merges.iter().flat_map(|v| v.to_le_bytes()).collect::<Vec<u8>>()));
    sheet.extend(rec(0x000A, &[]));
    globals.extend(sheet);
    globals
}

/// Wraps one stream called `Workbook` in a compound file with 512-byte sectors.
fn compound(stream: &[u8]) -> Vec<u8> {
    compound_named("Workbook", stream)
}

fn compound_named(stream_name: &str, stream: &[u8]) -> Vec<u8> {
    const END: u32 = 0xFFFF_FFFE;
    const FREE: u32 = 0xFFFF_FFFF;
    let mini = stream.len() < 4096;
    let mut sectors: Vec<Vec<u8>> = Vec::new();
    let mut fat: Vec<u32> = Vec::new();
    let chain = |sectors: &mut Vec<Vec<u8>>, fat: &mut Vec<u32>, data: &[u8], size: usize| -> u32 {
        let first = sectors.len() as u32;
        let n = data.len().div_ceil(size).max(1);
        for i in 0..n {
            let mut s = data[i * size..((i + 1) * size).min(data.len())].to_vec();
            s.resize(512, 0);
            sectors.push(s);
            fat.push(if i + 1 == n { END } else { first + i as u32 + 1 });
        }
        first
    };
    let (start, mini_fat_start, mini_fat_count, root_start, root_size) = if mini {
        // The stream lives in the mini stream (64-byte sectors) held by the root entry.
        let mut mini_stream = stream.to_vec();
        let n = stream.len().div_ceil(64);
        mini_stream.resize(n * 64, 0);
        let mini_fat: Vec<u8> = (0..n).flat_map(|i| if i + 1 == n { END } else { i as u32 + 1 }.to_le_bytes()).collect();
        let root = chain(&mut sectors, &mut fat, &mini_stream, 512);
        let mf = chain(&mut sectors, &mut fat, &mini_fat, 512);
        (0u32, mf, 1u32, root, mini_stream.len() as u64)
    } else {
        (chain(&mut sectors, &mut fat, stream, 512), END, 0, END, 0)
    };
    let mut directory = vec![0u8; 512];
    let mut entry = |at: usize, name: &str, kind: u8, child: u32, start: u32, size: u64| {
        let units: Vec<u16> = name.encode_utf16().chain([0]).collect();
        for (i, u) in units.iter().enumerate() {
            directory[at + i * 2..at + i * 2 + 2].copy_from_slice(&u.to_le_bytes());
        }
        directory[at + 64..at + 66].copy_from_slice(&((units.len() * 2) as u16).to_le_bytes());
        directory[at + 66] = kind;
        directory[at + 68..at + 72].copy_from_slice(&FREE.to_le_bytes());
        directory[at + 72..at + 76].copy_from_slice(&FREE.to_le_bytes());
        directory[at + 76..at + 80].copy_from_slice(&child.to_le_bytes());
        directory[at + 116..at + 120].copy_from_slice(&start.to_le_bytes());
        directory[at + 120..at + 128].copy_from_slice(&size.to_le_bytes());
    };
    entry(0, "Root Entry", 5, 1, root_start, root_size);
    entry(128, stream_name, 2, FREE, start, stream.len() as u64);
    let dir = chain(&mut sectors, &mut fat, &directory, 512);
    let fat_sector = sectors.len() as u32;
    fat.push(0xFFFF_FFFD);
    let mut fat_bytes: Vec<u8> = fat.iter().flat_map(|v| v.to_le_bytes()).collect();
    fat_bytes.resize(512, 0xFF);
    sectors.push(fat_bytes);

    let mut header = vec![0u8; 512];
    header[..8].copy_from_slice(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    header[24..26].copy_from_slice(&0x3Eu16.to_le_bytes());
    header[26..28].copy_from_slice(&3u16.to_le_bytes());
    header[28..30].copy_from_slice(&0xFFFEu16.to_le_bytes());
    header[30..32].copy_from_slice(&9u16.to_le_bytes());
    header[32..34].copy_from_slice(&6u16.to_le_bytes());
    header[44..48].copy_from_slice(&1u32.to_le_bytes());
    header[48..52].copy_from_slice(&dir.to_le_bytes());
    header[56..60].copy_from_slice(&4096u32.to_le_bytes());
    header[60..64].copy_from_slice(&mini_fat_start.to_le_bytes());
    header[64..68].copy_from_slice(&mini_fat_count.to_le_bytes());
    header[68..72].copy_from_slice(&END.to_le_bytes());
    for i in 0..109 {
        let v = if i == 0 { fat_sector } else { FREE };
        header[76 + i * 4..80 + i * 4].copy_from_slice(&v.to_le_bytes());
    }
    let mut file = header;
    for s in sectors {
        file.extend(s);
    }
    file
}

fn check(book: &Workbook) {
    assert!(book.is_xls());
    assert_eq!(book.sheet_names(), ["Ledger", "Chart1"]);
    let range = book.range("Ledger").expect("the worksheet reads");
    assert_eq!(range.get(0, 0), Value::Text("Policy"));
    assert_eq!(range.get(0, 1), Value::Text("Δelta-Kommissie"));
    assert_eq!(range.get(1, 0), Value::Number(1234.56));
    assert_eq!(range.get(1, 1), Value::Number(-42.0));
    assert_eq!(range.get(1, 2), Value::Number(19.99));
    assert_eq!(range.get(2, 0), Value::Date(45_000.0));
    assert_eq!(range.get(2, 1), Value::Date(45_001.0));
    assert_eq!(range.get(3, 0), Value::Text("inline label"));
    assert_eq!(range.get(3, 1), Value::Bool(true));
    assert_eq!(range.get(3, 2), Value::Error(excel::CellError::NotAvailable));
    assert_eq!(range.get(3, 5), Value::Empty);
    assert_eq!(range.get(4, 0), Value::Number(7.5));
    assert_eq!(range.get(4, 1), Value::Text("from a formula"));
    assert_eq!(range.area().map(|a| (a.first_row, a.first_col, a.last_row, a.last_col)), Some((0, 0, 4, 2)));
    assert_eq!(book.number_format(1), "dd/mm/yyyy");
    assert!(book.range("Chart1").is_err(), "a chart sheet has no cells");
    assert_eq!(book.sheets()[1].kind, excel::SheetKind::Chart);
    assert!(book.sheets()[0].is_worksheet());
    let merged: Vec<String> = book.merged_cells("Ledger").unwrap().iter().map(|a| a.name()).collect();
    assert_eq!(merged, ["A6:C6", "B8:B9"]);

    // Streaming gives the same rows.
    let mut rows = book.rows("Ledger").unwrap();
    let mut seen = Vec::new();
    while let Some(row) = rows.next_row().unwrap() {
        seen.push((row.index, row.cells().count()));
    }
    assert_eq!(seen, [(0, 2), (1, 3), (2, 2), (3, 3), (4, 2)]);
    assert!(book.tables().unwrap().is_empty());
}

#[test]
fn reads_every_kind_of_cell_from_the_regular_stream() {
    let book = Workbook::from_bytes(compound(&workbook_stream(false, 5000))).expect("opens");
    check(&book);
    assert!(!book.is_1904());
}

#[test]
fn reads_a_small_workbook_from_the_mini_stream() {
    let book = Workbook::from_bytes(compound(&workbook_stream(true, 0))).expect("opens");
    check(&book);
    assert!(book.is_1904());
}

#[test]
fn a_password_and_formats_older_than_excel_5_are_refused_plainly() {
    let mut locked = workbook_stream(false, 0);
    // FILEPASS straight after the BOF.
    let at = 4 + 16;
    locked.splice(at..at, rec(0x002F, &[0u8; 6]));
    assert!(matches!(Workbook::from_bytes(compound(&locked)), Err(excel::Error::Encrypted)));

    let mut biff4 = workbook_stream(false, 0);
    biff4[4..6].copy_from_slice(&0x0400u16.to_le_bytes());
    let err = Workbook::from_bytes(compound(&biff4)).err().expect("refused");
    assert!(err.to_string().contains("BIFF5 and BIFF8"), "{err}");

    let err = excel::Editor::from_bytes(compound(&workbook_stream(false, 0))).err().expect("refused");
    assert!(err.to_string().contains(".xls"), "{err}");
}

#[test]
fn damaged_files_are_errors_not_panics() {
    let good = compound(&workbook_stream(false, 5000));
    for cut in [8, 100, 511, 600, 1500, good.len() - 700] {
        let _ = Workbook::from_bytes(good[..cut].to_vec());
    }
    let mut garbage = good.clone();
    for (i, b) in garbage.iter_mut().enumerate().skip(512) {
        *b = (i * 31 % 251) as u8;
    }
    let _ = Workbook::from_bytes(garbage);
}

/// A one-sheet Excel 5.0/95 (BIFF5) stream: byte strings in the code page 1251 (Cyrillic), a number with a
/// date format, and a formula `1+2` with a text-less result.
fn biff5_stream(codepage: u16, text: &[u8]) -> Vec<u8> {
    let bof = |kind: u16| rec(0x0809, &[0x0500u16.to_le_bytes(), kind.to_le_bytes(), [0, 0], [0, 0]].concat());
    let mut globals = bof(0x0005);
    globals.extend(rec(0x0042, &codepage.to_le_bytes()));
    globals.extend(rec(0x0022, &0u16.to_le_bytes()));
    globals.extend(rec(0x041E, &[164u16.to_le_bytes().to_vec(), vec![8], b"dd/mm/yy".to_vec()].concat()));
    for ifmt in [0u16, 164] {
        let mut xf = vec![0u8; 12];
        xf[2..4].copy_from_slice(&ifmt.to_le_bytes());
        globals.extend(rec(0x00E0, &xf));
    }
    let bound_at = globals.len();
    globals.extend(rec(0x0085, &[vec![0; 4], vec![0, 0, 5], b"Sheet".to_vec()].concat()));
    globals.extend(rec(0x000A, &[]));
    let offset = globals.len() as u32;
    globals[bound_at + 4..bound_at + 8].copy_from_slice(&offset.to_le_bytes());

    let mut sheet = bof(0x0010);
    sheet.extend(rec(0x0204, &[cell(0, 0, 0), (text.len() as u16).to_le_bytes().to_vec(), text.to_vec()].concat()));
    sheet.extend(rec(0x0203, &[cell(1, 0, 1), 45_000f64.to_le_bytes().to_vec()].concat()));
    // 1+2: ptgInt 1, ptgInt 2, ptgAdd. A BIFF5 formula record has the same layout as BIFF8.
    let tokens = [vec![0x1E, 1, 0], vec![0x1E, 2, 0], vec![0x03]].concat();
    sheet.extend(rec(
        0x0006,
        &[cell(2, 0, 0), 3f64.to_le_bytes().to_vec(), vec![0; 6], (tokens.len() as u16).to_le_bytes().to_vec(), tokens].concat(),
    ));
    sheet.extend(rec(0x000A, &[]));
    globals.extend(sheet);
    globals
}

#[test]
fn reads_an_excel_5_workbook_from_a_book_stream() {
    // "Привет" in Windows-1251.
    let stream = biff5_stream(1251, &[0xCF, 0xF0, 0xE8, 0xE2, 0xE5, 0xF2]);
    let book = Workbook::from_bytes(compound_named("Book", &stream)).expect("opens");
    assert!(book.is_xls());
    assert_eq!(book.sheet_names(), ["Sheet"]);
    let range = book.range_with_formulas("Sheet").unwrap();
    assert_eq!(range.get(0, 0), Value::Text("\u{41F}\u{440}\u{438}\u{432}\u{435}\u{442}"));
    assert_eq!(range.get(1, 0), Value::Date(45_000.0));
    assert_eq!(book.number_format(1), "dd/mm/yy");
    assert_eq!(range.get(2, 0), Value::Number(3.0));
    assert_eq!(range.formula(2, 0), Some("1+2"));

    // The same bytes in Windows-1252 (the default) and 1250 give the other letters.
    let west = Workbook::from_bytes(compound_named("Book", &biff5_stream(1252, &[0xE9, 0xE4]))).unwrap();
    assert_eq!(west.range("Sheet").unwrap().get(0, 0), Value::Text("\u{E9}\u{E4}"));
    let central = Workbook::from_bytes(compound_named("Book", &biff5_stream(1250, &[0xB3, 0xF5]))).unwrap();
    assert_eq!(central.range("Sheet").unwrap().get(0, 0), Value::Text("\u{142}\u{151}"));
    // A code page it has no table for is read as 1252 rather than refused.
    let other = Workbook::from_bytes(compound_named("Book", &biff5_stream(932, b"plain"))).unwrap();
    assert_eq!(other.range("Sheet").unwrap().get(0, 0), Value::Text("plain"));
    // Also found under the name `Workbook`.
    assert!(Workbook::from_bytes(compound(&stream)).is_ok());
}

#[test]
fn crafted_formulas_and_names_are_errors_or_nothing_never_panics() {
    // Every cut and every flipped byte of a stream that has formulas, names and shared formulas.
    let book = std::fs::read(format!("{}/tests/xls_fixtures/formulas.xls", env!("CARGO_MANIFEST_DIR"))).unwrap();
    let mut seed = 0x1234_5678u32;
    for round in 0..300 {
        let mut copy = book.clone();
        for _ in 0..8 {
            seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            let at = 512 + (seed as usize >> 4) % (copy.len() - 512);
            copy[at] = (seed >> 24) as u8;
        }
        if round % 10 == 0 {
            copy.truncate(copy.len() - round * 7);
        }
        if let Ok(b) = Workbook::from_bytes(copy) {
            let _ = b.defined_names();
            for name in b.sheet_names() {
                let _ = b.range_with_formulas(name);
            }
        }
    }
}
