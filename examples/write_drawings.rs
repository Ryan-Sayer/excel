//! Writes a workbook with pictures and one of every chart, with made-up data.
//!
//! `cargo run --example write_drawings [out.xlsx]`

use std::io::Write;

use excel::write::{Chart, ChartKind, Color, Format, Grouping, Hyperlink, Image, Legend, Note, Series, Workbook};

fn main() -> excel::Result<()> {
    let out = std::env::args().nth(1).unwrap_or_else(|| "target/write_drawings.xlsx".to_string());
    let mut book = Workbook::new();
    let data = book.add_sheet("Data")?;
    let charts = book.add_sheet("Charts")?;
    let pictures = book.add_sheet("Pictures")?;

    // Twelve months of made-up figures for three products.
    {
        let s = book.sheet(data);
        for (c, head) in ["Month", "Widgets", "Gadgets", "Gizmos", "Spend"].iter().enumerate() {
            s.write(0, c as u16, *head, None)?;
        }
        let months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
        for (i, m) in months.iter().enumerate() {
            let r = i as u32 + 1;
            let t = i as f64;
            s.write(r, 0, *m, None)?;
            s.write(r, 1, 120.0 + 9.0 * t + (t * 1.3).sin() * 15.0, None)?;
            s.write(r, 2, 90.0 + 5.0 * t + (t * 0.7).cos() * 12.0, None)?;
            s.write(r, 3, 60.0 + 11.0 * t - (t * 0.5).sin() * 10.0, None)?;
            s.write(r, 4, 40.0 + 6.0 * t, None)?;
        }
    }

    // One chart of every kind, plus the stacked variants, in a grid of 8 columns by 16 rows.
    let three = |kind: ChartKind| {
        Chart::new(kind)
            .series(Series::new("Data!$B$2:$B$13").name_from("Data!$B$1").categories("Data!$A$2:$A$13").colour(Color::hex("#1F77B4")))
            .series(Series::new("Data!C2:C13").name_from("Data!C1").categories("Data!A2:A13"))
            .series(Series::new("Data!$D$2:$D$13").name("Gizmos").categories("Data!$A$2:$A$13"))
    };
    let kinds: Vec<(&str, Chart)> = vec![
        ("Column", three(ChartKind::Column).title("Column").x_axis_title("Month").y_axis_title("Units")),
        ("Bar", three(ChartKind::Bar).title("Bar").x_axis_title("Month").y_axis_title("Units").legend(Legend::Bottom)),
        ("Line", three(ChartKind::Line).title("Line").legend(Legend::Top)),
        ("Pie", Chart::new(ChartKind::Pie).title("Pie").series(Series::new("Data!$B$2:$B$5").name("Widgets").categories("Data!$A$2:$A$5"))),
        (
            "Doughnut",
            Chart::new(ChartKind::Doughnut)
                .title("Doughnut")
                .legend(Legend::Left)
                .series(Series::new("Data!$B$2:$B$5").name("Widgets").categories("Data!$A$2:$A$5")),
        ),
        (
            "Scatter",
            Chart::new(ChartKind::Scatter)
                .title("Scatter")
                .x_axis_title("Spend")
                .y_axis_title("Widgets")
                .legend(Legend::None)
                .series(Series::new("Data!$B$2:$B$13").name("Widgets by spend").categories("Data!$E$2:$E$13")),
        ),
        ("Area", three(ChartKind::Area).title("Area")),
        ("Column stacked", three(ChartKind::Column).grouping(Grouping::Stacked).title("Column stacked")),
        ("Column percent", three(ChartKind::Column).grouping(Grouping::PercentStacked).title("Column percent stacked")),
        ("Bar stacked", three(ChartKind::Bar).grouping(Grouping::Stacked).title("Bar stacked")),
        ("Line stacked", three(ChartKind::Line).grouping(Grouping::Stacked).title("Line stacked")),
        ("Area percent", three(ChartKind::Area).grouping(Grouping::PercentStacked).title("Area percent stacked")),
    ];
    for (i, (_, chart)) in kinds.into_iter().enumerate() {
        let (row, col) = (1 + (i as u32 / 3) * 16, 1 + (i as u16 % 3) * 9);
        book.sheet(charts).insert_chart(row, col, chart.size(480, 288).offset(4, 2))?;
    }

    // Pictures, and a chart sharing their sheet's drawing.
    let png = Image::from_bytes(test_png(200, 100))?;
    let jpeg = Image::from_bytes(test_jpeg(160, 96))?;
    let s = book.sheet(pictures);
    s.insert_image(1, 1, png.clone().alt_text("A blue and green gradient"));
    s.insert_image(1, 5, png.clone().scale(0.5, 0.5).offset(4, 2));
    s.insert_image(8, 1, jpeg.clone().alt_text("A grey gradient"));
    s.insert_image(8, 4, jpeg.size(80, 80));
    s.insert_chart(
        16,
        1,
        Chart::new(ChartKind::Column).title("Chart beside pictures").series(Series::new("Data!B2:B7")).legend(Legend::None),
    )?;
    // Notes, links, a filter and rich text on the same sheet, so its drawing, the notes' VML and the
    // links all share one set of relationships.
    let bold = Format::new().bold();
    s.note(0, 0, Note::new("Pictures and a chart, with a note beside them.").author("Example"))?;
    s.hyperlink(0, 10, Hyperlink::url("https://example.com").text("Example site"), None)?;
    s.hyperlink(1, 10, Hyperlink::internal("Data!A1").text("Back to the data"), None)?;
    s.write_rich(2, 10, &[("Total: ", Some(&bold)), ("R 1,200", None)], None)?;
    s.write(4, 10, "Name", None)?.write(5, 10, "Acme", None)?.write(6, 10, "Fynbos Tea", None)?;
    s.autofilter(excel::Area::parse("K5:K7")?);

    book.save(&out)?;
    println!("{out}");
    Ok(())
}

/// A PNG of a colour gradient, without any dependency beyond the crate's own.
fn test_png(w: u32, h: u32) -> Vec<u8> {
    let mut raw = Vec::new();
    for y in 0..h {
        raw.push(0);
        for x in 0..w {
            raw.extend_from_slice(&[(x * 255 / w) as u8, (y * 255 / h) as u8, 160]);
        }
    }
    let mut z = flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
    z.write_all(&raw).unwrap();
    let idat = z.finish().unwrap();
    let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
    let mut ihdr = Vec::new();
    ihdr.extend_from_slice(&w.to_be_bytes());
    ihdr.extend_from_slice(&h.to_be_bytes());
    ihdr.extend_from_slice(&[8, 2, 0, 0, 0]);
    for (kind, body) in [(b"IHDR", ihdr), (b"IDAT", idat), (b"IEND", Vec::new())] {
        png.extend_from_slice(&(body.len() as u32).to_be_bytes());
        let mut crc = crc32fast::Hasher::new();
        crc.update(kind);
        crc.update(&body);
        png.extend_from_slice(kind);
        png.extend_from_slice(&body);
        png.extend_from_slice(&crc.finalize().to_be_bytes());
    }
    png
}

/// A grey-gradient baseline JPEG: every 8x8 block is one flat shade, so each block is just a DC
/// value. Width and height must be multiples of 8. Declared at 96 dpi.
fn test_jpeg(w: u16, h: u16) -> Vec<u8> {
    let mut j = vec![0xFF, 0xD8];
    // JFIF, 96 dots per inch.
    j.extend_from_slice(&[0xFF, 0xE0, 0, 16]);
    j.extend_from_slice(b"JFIF\0");
    j.extend_from_slice(&[1, 1, 1, 0, 96, 0, 96, 0, 0]);
    // Quantisation: every step 8, so a DC difference is the shade difference.
    j.extend_from_slice(&[0xFF, 0xDB, 0, 67, 0]);
    j.extend_from_slice(&[8; 64]);
    j.extend_from_slice(&[0xFF, 0xC0, 0, 11, 8]);
    j.extend_from_slice(&h.to_be_bytes());
    j.extend_from_slice(&w.to_be_bytes());
    j.extend_from_slice(&[1, 1, 0x11, 0]);
    // DC table: categories 0 to 11, each a 4-bit code equal to the category.
    j.extend_from_slice(&[0xFF, 0xC4, 0, 31, 0x00]);
    j.extend_from_slice(&[0, 0, 0, 12, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
    j.extend_from_slice(&(0..12).collect::<Vec<u8>>());
    // AC table: one symbol, end of block, as the code "0".
    j.extend_from_slice(&[0xFF, 0xC4, 0, 20, 0x10]);
    j.extend_from_slice(&[1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
    j.push(0);
    j.extend_from_slice(&[0xFF, 0xDA, 0, 8, 1, 1, 0x00, 0, 63, 0]);
    let mut bits: Vec<bool> = Vec::new();
    let mut put = |value: u32, n: u32| (0..n).rev().for_each(|i| bits.push(value >> i & 1 == 1));
    let mut previous = 0i32;
    for by in 0..h / 8 {
        for bx in 0..w / 8 {
            let shade = 40 + (bx as i32 * 180 / (w / 8) as i32) + (by as i32 * 30 / (h / 8) as i32);
            let diff = (shade - 128) - previous;
            previous = shade - 128;
            let cat = 32 - diff.unsigned_abs().leading_zeros();
            put(cat, 4);
            if cat > 0 {
                put(if diff < 0 { (diff - 1) as u32 & ((1 << cat) - 1) } else { diff as u32 }, cat);
            }
            put(0, 1);
        }
    }
    while !bits.len().is_multiple_of(8) {
        bits.push(true);
    }
    for byte in bits.chunks(8) {
        let b = byte.iter().fold(0u8, |a, &bit| a << 1 | u8::from(bit));
        j.push(b);
        if b == 0xFF {
            j.push(0);
        }
    }
    j.extend_from_slice(&[0xFF, 0xD9]);
    j
}
