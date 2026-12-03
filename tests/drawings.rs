//! Pictures and charts in written workbooks. Made-up data only.

use excel::write::{Chart, ChartKind, Grouping, Image, Legend, Series, Table, TableColumn, Workbook as Writer};
use excel::{Area, Value, Workbook};

/// A solid-colour PNG: the header is all the writer reads, and Excel is happy with stored blocks.
fn tiny_png(w: u32, h: u32) -> Vec<u8> {
    fn crc(data: &[u8]) -> u32 {
        let mut c = !0u32;
        for &b in data {
            c ^= b as u32;
            for _ in 0..8 {
                c = if c & 1 == 1 { c >> 1 ^ 0xEDB8_8320 } else { c >> 1 };
            }
        }
        !c
    }
    let mut raw = Vec::new();
    for _ in 0..h {
        raw.push(0);
        raw.extend(std::iter::repeat_n([200u8, 40, 40], w as usize).flatten());
    }
    // zlib with one stored block (fine for small rows) plus its Adler-32.
    let mut z = vec![0x78, 0x01];
    for (i, chunk) in raw.chunks(65_535).enumerate() {
        let last = (i + 1) * 65_535 >= raw.len();
        z.push(u8::from(last));
        z.extend_from_slice(&(chunk.len() as u16).to_le_bytes());
        z.extend_from_slice(&(!(chunk.len() as u16)).to_le_bytes());
        z.extend_from_slice(chunk);
    }
    let (mut a, mut b) = (1u32, 0u32);
    for &x in &raw {
        a = (a + x as u32) % 65_521;
        b = (b + a) % 65_521;
    }
    z.extend_from_slice(&(b << 16 | a).to_be_bytes());
    let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
    let mut ihdr = Vec::new();
    ihdr.extend_from_slice(&w.to_be_bytes());
    ihdr.extend_from_slice(&h.to_be_bytes());
    ihdr.extend_from_slice(&[8, 2, 0, 0, 0]);
    for (kind, body) in [(&b"IHDR"[..], ihdr), (b"IDAT", z), (b"IEND", Vec::new())] {
        png.extend_from_slice(&(body.len() as u32).to_be_bytes());
        let mut both = kind.to_vec();
        both.extend_from_slice(&body);
        png.extend_from_slice(&both);
        png.extend_from_slice(&crc(&both).to_be_bytes());
    }
    png
}

fn has_part(bytes: &[u8], name: &str) -> bool {
    bytes.windows(name.len()).any(|w| w == name.as_bytes())
}

fn count_parts(bytes: &[u8], name: &str) -> usize {
    bytes.windows(name.len()).filter(|w| *w == name.as_bytes()).count()
}

#[test]
fn pictures_and_charts_are_written_and_the_workbook_still_reads() {
    let mut book = Writer::new();
    let data = book.add_sheet("Sales data").unwrap();
    let pics = book.add_sheet("Pics").unwrap();
    {
        let s = book.sheet(data);
        s.add_table(Table::new("Sales", Area::new(0, 0, 3, 1), vec![TableColumn::new("Month"), TableColumn::new("Rand")])).unwrap();
        for (i, (m, v)) in [("Jan", 10.0), ("Feb", 20.0), ("Mar", 15.0)].iter().enumerate() {
            s.write(i as u32 + 1, 0, *m, None).unwrap().write(i as u32 + 1, 1, *v, None).unwrap();
        }
        // A chart on the same sheet as a table: the relationship ids must not clash.
        s.insert_chart(
            0,
            3,
            Chart::new(ChartKind::Column)
                .title("Sales")
                .series(Series::new("B2:B4").name("2026").categories("A2:A4"))
                .x_axis_title("Month")
                .y_axis_title("Rand")
                .size(600, 360),
        )
        .unwrap();
    }
    {
        let s = book.sheet(pics);
        let png = tiny_png(40, 20);
        s.insert_image(1, 1, Image::from_bytes(png.clone()).unwrap().scale(0.5, 0.5).offset(4, 2).alt_text("A red block"));
        s.insert_image(5, 1, Image::from_bytes(png).unwrap());
        s.insert_chart(10, 1, Chart::new(ChartKind::Line).series(Series::new("'Sales data'!$B$2:$B$4")).legend(Legend::None)).unwrap();
    }
    let bytes = book.to_bytes().unwrap();
    for part in [
        "xl/drawings/drawing1.xml",
        "xl/drawings/drawing2.xml",
        "xl/drawings/_rels/drawing1.xml.rels",
        "xl/charts/chart1.xml",
        "xl/charts/chart2.xml",
        "xl/media/image1.png",
        "xl/worksheets/_rels/sheet1.xml.rels",
        "xl/worksheets/_rels/sheet2.xml.rels",
        "xl/tables/table1.xml",
    ] {
        assert!(has_part(&bytes, part), "missing {part}");
    }
    // The same picture twice is stored once (a name shows in both the local header and the directory).
    assert_eq!(count_parts(&bytes, "xl/media/image1.png"), 2);
    assert!(!has_part(&bytes, "xl/media/image2.png"));

    let wb = Workbook::from_reader(std::io::Cursor::new(bytes)).unwrap();
    assert_eq!(wb.sheets().len(), 2);
    let range = wb.range("Sales data").unwrap();
    assert_eq!(range.get(1, 1), Value::Number(10.0));
    assert_eq!(wb.tables().unwrap().len(), 1);
}

#[test]
fn a_sheet_without_drawings_gets_no_drawing_parts() {
    let mut book = Writer::new();
    let s = book.add_sheet("Plain").unwrap();
    book.sheet(s).write(0, 0, 1, None).unwrap();
    let bytes = book.to_bytes().unwrap();
    assert!(!has_part(&bytes, "xl/drawings"));
    assert!(!has_part(&bytes, "xl/media"));
    assert!(!has_part(&bytes, "xl/charts"));
    assert!(!has_part(&bytes, "Extension=\"png\""));
}

#[test]
fn bad_charts_and_pictures_are_refused() {
    let mut book = Writer::new();
    let s = book.add_sheet("S").unwrap();
    assert!(book.sheet(s).insert_chart(0, 0, Chart::new(ChartKind::Pie)).is_err());
    assert!(book.sheet(s).insert_chart(0, 0, Chart::new(ChartKind::Pie).series(Series::new("not a range"))).is_err());
    assert!(book.sheet(s).insert_chart(0, 0, Chart::new(ChartKind::Pie).series(Series::new("A1:A3").categories("B:B"))).is_err());
    assert!(Image::from_bytes(b"BM".to_vec()).is_err());
    assert!(Image::from_path("no/such/picture.png").is_err());
}

#[test]
fn every_kind_and_grouping_writes() {
    let kinds =
        [ChartKind::Column, ChartKind::Bar, ChartKind::Line, ChartKind::Pie, ChartKind::Doughnut, ChartKind::Scatter, ChartKind::Area];
    let mut book = Writer::new();
    let s = book.add_sheet("S").unwrap();
    for (i, kind) in kinds.into_iter().enumerate() {
        for (j, g) in [Grouping::Clustered, Grouping::Stacked, Grouping::PercentStacked].into_iter().enumerate() {
            let chart = Chart::new(kind).grouping(g).series(Series::new("A1:A3")).series(Series::new("B1:B3").categories("C1:C3"));
            book.sheet(s).insert_chart(i as u32 * 20, j as u16 * 10, chart).unwrap();
        }
    }
    assert!(has_part(&book.to_bytes().unwrap(), "xl/charts/chart21.xml"));
}
