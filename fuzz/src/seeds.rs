//! Writes the starting corpus for every fuzz target, from workbooks made up here with the crate's
//! own writer. Never put real workbooks in a corpus: fuzz runs upload what they find.
//!
//! usage: cargo run --bin seeds -- <corpus folder>

use std::io::Read;
use std::path::Path;

use excel::Area;
use excel::write::{CellValue, Chart, ChartKind, Format, Hyperlink, Image, Note, Series, Table, TableColumn, Workbook};

fn books() -> excel::Result<Vec<Vec<u8>>> {
    let mut out = Vec::new();

    // Plain values of every kind.
    let mut b = Workbook::new();
    let s = b.add_sheet("Values")?;
    let date = b.add_format(Format::new().num_format("yyyy-mm-dd hh:mm"));
    let ws = b.sheet(s);
    ws.write(0, 0, "Text", None)?.write(0, 1, 1.5, None)?.write(0, 2, true, None)?;
    ws.write(1, 0, CellValue::Date(46_327.25), Some(date))?.write(1, 1, CellValue::Error(excel::CellError::NotAvailable), None)?;
    ws.write(2, 0, "tab\tand _x000D_ and <angle> & amp", None)?.write(2, 3, -0.000_001, None)?;
    ws.merge(Area::parse("E1:F2")?);
    out.push(b.to_bytes()?);

    // A table with calculated columns, shared and dynamic formulas, a second sheet and a name.
    let mut b = Workbook::new();
    let money = b.add_format(Format::new().num_format("#,##0.00"));
    let data = b.add_sheet("Data")?;
    let rates = b.add_sheet("Rates 2026")?;
    b.sheet(rates).write(0, 0, "Code", None)?.write(0, 1, "Rate", None)?.write(1, 0, "A", None)?.write(1, 1, 0.25, None)?;
    let ws = b.sheet(data);
    ws.add_table(Table::new(
        "Ledger",
        Area::new(0, 0, 3, 2),
        vec![TableColumn::new("Code"), TableColumn::new("Amount").format(money), TableColumn::new("Share").formula("=[@Amount]*0.15")],
    ))?;
    for r in 1..=3u32 {
        ws.write(r, 0, "A", None)?.write(r, 1, f64::from(r) * 100.0, Some(money))?;
    }
    ws.formula(5, 1, "=SUM(Ledger[Amount])", Some(money), 600.0)?;
    ws.dynamic_formula(7, 0, "=SORT(Ledger[Amount])", None)?;
    for r in 10..14 {
        ws.formula(r, 0, "=$B$6/2", None, 300.0)?;
    }
    b.define_name("Codes", "='Rates 2026'!$A$2:$A$2");
    out.push(b.to_bytes()?);

    // Links, notes, a filter, rich text, a picture and a chart.
    let mut b = Workbook::new();
    let s = b.add_sheet("Extras")?;
    let bold = Format::new().bold();
    let ws = b.sheet(s);
    for r in 0..5u32 {
        ws.write(r, 0, f64::from(r), None)?;
    }
    ws.hyperlink(0, 2, Hyperlink::url("https://example.com").text("Example").tip("tip"), None)?;
    ws.hyperlink(1, 2, Hyperlink::internal("Extras!A1"), None)?;
    ws.note(2, 2, Note::new("A note\nwith two lines").author("Someone"))?;
    ws.write_rich(3, 2, &[("Bold ", Some(&bold)), ("plain", None)], None)?;
    ws.autofilter(Area::parse("A1:A5")?);
    ws.insert_image(6, 2, Image::from_bytes(tiny_png())?);
    ws.insert_chart(10, 2, Chart::new(ChartKind::Column).title("Chart").series(Series::new("Extras!A1:A5")))?;
    out.push(b.to_bytes()?);

    // Hidden sheets and a big-ish block, so the parallel range reader has several chunks.
    let mut b = Workbook::new();
    let s = b.add_sheet("Big")?;
    let h = b.add_sheet("Hidden")?;
    b.sheet(h).write(0, 0, "hidden", None)?.hide();
    let ws = b.sheet(s);
    for r in 0..3000u32 {
        ws.write(r, 0, f64::from(r), None)?.write(r, 1, if r % 2 == 0 { "even" } else { "odd" }, None)?;
    }
    out.push(b.to_bytes()?);
    Ok(out)
}

/// A 2x2 PNG.
fn tiny_png() -> Vec<u8> {
    let raw = [0u8, 255, 0, 0, 0, 255, 0, 0u8, 0, 0, 255, 255, 255, 255];
    let mut z = flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
    std::io::Write::write_all(&mut z, &raw).unwrap();
    let idat = z.finish().unwrap();
    let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
    let mut ihdr = 2u32.to_be_bytes().to_vec();
    ihdr.extend(2u32.to_be_bytes());
    ihdr.extend([8, 2, 0, 0, 0]);
    for (kind, body) in [(&b"IHDR"[..], ihdr), (b"IDAT", idat), (b"IEND", Vec::new())] {
        png.extend((body.len() as u32).to_be_bytes());
        let mut chunk = kind.to_vec();
        chunk.extend(&body);
        png.extend(&chunk);
        png.extend(crc32fast::hash(&chunk).to_be_bytes());
    }
    png
}

/// The parts of a package by name, inflated.
fn parts(bytes: &[u8]) -> Vec<(String, Vec<u8>)> {
    let u16_at = |at: usize| u16::from_le_bytes([bytes[at], bytes[at + 1]]) as usize;
    let u32_at = |at: usize| u32::from_le_bytes([bytes[at], bytes[at + 1], bytes[at + 2], bytes[at + 3]]) as usize;
    let end = (0..=bytes.len() - 22).rev().find(|&i| bytes[i..i + 4] == [0x50, 0x4b, 0x05, 0x06]).expect("a zip");
    let (count, mut at) = (u16_at(end + 10), u32_at(end + 16));
    let mut out = Vec::new();
    for _ in 0..count {
        let (method, size, name_len, extra, comment, local) =
            (u16_at(at + 10), u32_at(at + 20), u16_at(at + 28), u16_at(at + 30), u16_at(at + 32), u32_at(at + 42));
        let name = String::from_utf8_lossy(&bytes[at + 46..at + 46 + name_len]).into_owned();
        at += 46 + name_len + extra + comment;
        let start = local + 30 + u16_at(local + 26) + u16_at(local + 28);
        let raw = &bytes[start..start + size];
        let data = if method == 0 {
            raw.to_vec()
        } else {
            let mut v = Vec::new();
            flate2::read::DeflateDecoder::new(raw).read_to_end(&mut v).expect("inflates");
            v
        };
        out.push((name, data));
    }
    out
}

fn main() {
    let dir = std::env::args().nth(1).unwrap_or_else(|| "corpus".into());
    let dir = Path::new(&dir);
    for t in ["open", "edit", "sheet_parts", "formula"] {
        std::fs::create_dir_all(dir.join(t)).expect("makes the corpus folder");
    }
    let books = books().expect("builds the made-up workbooks");
    for (i, book) in books.iter().enumerate() {
        std::fs::write(dir.join("open").join(format!("book{i}.xlsx")), book).unwrap();
        std::fs::write(dir.join("edit").join(format!("book{i}.xlsx")), book).unwrap();
        // The same workbook as loose parts: sheet, shared strings, styles, workbook, split by 0xFF.
        let all = parts(book);
        let get = |name: &str| all.iter().find(|(n, _)| n == name).map(|(_, d)| d.clone()).unwrap_or_default();
        for (sheet_no, (name, sheet)) in all.iter().filter(|(n, _)| n.starts_with("xl/worksheets/sheet")).enumerate() {
            let _ = name;
            let mut seed = sheet.clone();
            for part in ["xl/sharedStrings.xml", "xl/styles.xml"] {
                seed.push(0xFF);
                seed.extend(get(part));
            }
            std::fs::write(dir.join("sheet_parts").join(format!("book{i}-sheet{sheet_no}")), seed).unwrap();
        }
    }
    let formulas = [
        "=SUM(A1:A10)",
        "=XLOOKUP([@Code],Rates[Code],Rates[Rate])",
        "=LET(x,A1,LAMBDA(y,x+y)(2))",
        "=SUM(A6#)+'My sheet'!B6#",
        "=IFERROR(VLOOKUP(\"a\"\"b\",Sheet1!$A:$B,2,FALSE),\"\")",
        "=GROUPBY(T[Who],T[Amount],SUM)",
        "=Table1[[#This Row],[Amount]]*{1,2;3,4}",
        "=_xlfn.CONCAT(A1,B1)&TEXT(NOW(),\"yyyy\")",
    ];
    for (i, f) in formulas.iter().enumerate() {
        std::fs::write(dir.join("formula").join(format!("f{i}")), f).unwrap();
    }
    println!("seeds written to {}", dir.display());
}
