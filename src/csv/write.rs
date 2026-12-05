//! Writing rows of values as CSV text.

use std::io::Write;

use super::infer::classify;
use super::{CsvQuoting, CsvWriteOptions, DateFormat, LineEnding};
use crate::error::Result;
use crate::read::{Range, Value};

impl Range<'_> {
    /// The range as CSV text: one line for each row, every row as wide as the range, starting at the
    /// range's first cell. Works for a range read from any kind of file.
    ///
    /// Numbers are written in their shortest form that reads back exactly (`710.49`, never `1e3`
    /// for a thousand); dates as ISO (change it with [`CsvWriteOptions::date_format`]), booleans as
    /// `TRUE` and `FALSE`, errors as `#N/A` and the like, and a formula by its last calculated value.
    /// Text is quoted where it has to be; see [`CsvQuoting`]. An empty range gives an empty string.
    ///
    /// Excel needs a byte order mark to read non-English text: pass
    /// [`CsvWriteOptions::for_excel`], and the string starts with `U+FEFF`. When you write the string
    /// to a file, write its bytes as they are.
    ///
    /// # Panics
    ///
    /// If the options are invalid ([`CsvWriteOptions::validate`]). [`write_csv`](Range::write_csv)
    /// gives an error instead.
    ///
    /// ```
    /// use excel::{CsvWriteOptions, Workbook};
    ///
    /// let mut w = excel::write::Workbook::new();
    /// let id = w.add_sheet("Sales")?;
    /// let sheet = w.sheet(id);
    /// sheet.write(0, 0, "Item", None)?.write(0, 1, "Price", None)?;
    /// sheet.write(1, 0, "Pen, blue", None)?.write(1, 1, 12.5, None)?;
    /// let book = Workbook::from_bytes(w.to_bytes()?)?;
    ///
    /// let csv = book.range("Sales")?.to_csv(&CsvWriteOptions::new());
    /// assert_eq!(csv, "Item,Price\r\n\"Pen, blue\",12.5\r\n");
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn to_csv(&self, options: &CsvWriteOptions) -> String {
        let mut out = Vec::new();
        if let Err(e) = self.write_csv(&mut out, options) {
            panic!("invalid CSV write options: {e}");
        }
        String::from_utf8(out).expect("CSV output is UTF-8")
    }

    /// Writes the range as CSV to anything that writes: a file, a network stream, a `Vec<u8>`. The
    /// same output as [`to_csv`](Range::to_csv), as UTF-8 bytes, a few rows at a time, so a big range
    /// is not built up in memory twice. Wrap a file in a [`BufWriter`](std::io::BufWriter) if you
    /// are writing to disk.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`](crate::Error::Invalid) for invalid options ([`CsvWriteOptions::validate`]),
    /// and [`Error::Io`](crate::Error::Io) if the writer fails.
    ///
    /// ```no_run
    /// use excel::{CsvWriteOptions, Workbook};
    ///
    /// let book = Workbook::open("report.xlsx")?;
    /// let file = std::io::BufWriter::new(std::fs::File::create("report.csv")?);
    /// book.range("Data")?.write_csv(file, &CsvWriteOptions::for_excel())?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn write_csv(&self, mut writer: impl Write, options: &CsvWriteOptions) -> Result<()> {
        options.validate()?;
        let width = self.width();
        emit(&mut writer, options, self.date1904(), self.height(), width, |r, row| {
            row.clear();
            row.extend((0..width).map(|c| self.at(r, c)));
        })
    }
}

/// Writes `height` rows of `width` values. `fill` puts the values of row `r` (counted from 0, called
/// in order) into the vector it is given.
pub(crate) fn emit<'a, W: Write + ?Sized>(
    w: &mut W,
    o: &CsvWriteOptions,
    date1904: bool,
    height: usize,
    width: usize,
    mut fill: impl FnMut(usize, &mut Vec<Value<'a>>),
) -> Result<()> {
    let mut buf: Vec<u8> = Vec::with_capacity(1 << 16);
    if o.bom {
        buf.extend_from_slice(&[0xEF, 0xBB, 0xBF]);
    }
    let mut row = Vec::with_capacity(width);
    let mut scratch = String::new();
    for r in 0..height {
        fill(r, &mut row);
        for (c, v) in row.iter().enumerate() {
            if c > 0 {
                buf.push(o.delimiter);
            }
            field(&mut buf, &mut scratch, o, *v, date1904);
        }
        buf.extend_from_slice(match o.line_ending {
            LineEnding::Lf => b"\n",
            LineEnding::CrLf => b"\r\n",
        });
        if buf.len() >= 1 << 16 {
            w.write_all(&buf)?;
            buf.clear();
        }
    }
    w.write_all(&buf)?;
    Ok(())
}

fn field(buf: &mut Vec<u8>, scratch: &mut String, o: &CsvWriteOptions, v: Value<'_>, date1904: bool) {
    scratch.clear();
    let always = o.quoting == CsvQuoting::Always;
    let (text, is_text): (&str, bool) = match v {
        Value::Empty => ("", false),
        Value::Number(n) => {
            number_text(n, o.decimal_comma, scratch);
            (scratch.as_str(), false)
        }
        Value::Date(n) => {
            date_text(n, date1904, &o.date_format, scratch);
            (scratch.as_str(), false)
        }
        Value::Bool(b) => (if b { "TRUE" } else { "FALSE" }, false),
        Value::Error(e) => (e.as_str(), false),
        Value::Text(t) => {
            if o.guard_formulas && t.starts_with(['=', '+', '-', '@', '\t', '\r']) {
                scratch.push('\'');
                scratch.push_str(t);
                (scratch.as_str(), true)
            } else {
                (t, true)
            }
        }
    };
    let quote = always
        || needs_quotes(text, o)
        || (is_text && (o.quoting == CsvQuoting::Text || (!text.is_empty() && would_be_read_as_other(text))));
    if !quote {
        buf.extend_from_slice(text.as_bytes());
        return;
    }
    buf.push(o.quote);
    for &b in text.as_bytes() {
        if b == o.quote {
            buf.push(b);
        }
        buf.push(b);
    }
    buf.push(o.quote);
}

fn needs_quotes(text: &str, o: &CsvWriteOptions) -> bool {
    text.bytes().any(|b| b == o.delimiter || b == o.quote || b == b'\r' || b == b'\n')
}

/// Text that reading would turn into a number, boolean or date.
fn would_be_read_as_other(text: &str) -> bool {
    classify(text, false).is_some() || classify(text, true).is_some()
}

/// The shortest text that reads back as the same number, with no exponent for ordinary sizes.
fn number_text(n: f64, decimal_comma: bool, out: &mut String) {
    use std::fmt::Write;
    if n == 0.0 {
        out.push('0');
        return;
    }
    let a = n.abs();
    // `{}` never uses an exponent, which suits money; keep the exponent for the absurdly big and small.
    let _ = if a >= 1e21 || a < 1e-9 { write!(out, "{n:e}") } else { write!(out, "{n}") };
    if decimal_comma {
        *out = out.replace('.', ",");
    }
}

const MONTHS: [&str; 12] =
    ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

fn date_text(n: f64, date1904: bool, format: &DateFormat, out: &mut String) {
    use std::fmt::Write;
    let d = crate::date::from_serial(n, date1904);
    let ms_total = (d.second * 1000.0).round() as u32;
    let (sec, ms) = (ms_total / 1000, ms_total % 1000);
    let time = |out: &mut String| {
        let _ = write!(out, "{:02}:{:02}:{:02}", d.hour, d.minute, sec);
        if ms > 0 {
            let _ = write!(out, ".{ms:03}");
        }
    };
    match format {
        DateFormat::Iso => {
            if !date1904 && (0.0..1.0).contains(&n) {
                time(out);
                return;
            }
            out.push_str(&d.ymd());
            if d.hour != 0 || d.minute != 0 || ms_total != 0 {
                out.push(' ');
                time(out);
            }
        }
        DateFormat::Custom(pattern) => {
            let mut chars = pattern.chars();
            while let Some(c) = chars.next() {
                if c != '%' {
                    out.push(c);
                    continue;
                }
                match chars.next() {
                    Some('Y') => {
                        let _ = write!(out, "{:04}", d.year);
                    }
                    Some('y') => {
                        let _ = write!(out, "{:02}", d.year.rem_euclid(100));
                    }
                    Some('m') => {
                        let _ = write!(out, "{:02}", d.month);
                    }
                    Some('d') => {
                        let _ = write!(out, "{:02}", d.day);
                    }
                    Some('e') => {
                        let _ = write!(out, "{}", d.day);
                    }
                    Some('H') => {
                        let _ = write!(out, "{:02}", d.hour);
                    }
                    Some('M') => {
                        let _ = write!(out, "{:02}", d.minute);
                    }
                    Some('S') => {
                        let _ = write!(out, "{sec:02}");
                    }
                    Some('B') => out.push_str(MONTHS[(d.month as usize).clamp(1, 12) - 1]),
                    Some('b') => out.push_str(&MONTHS[(d.month as usize).clamp(1, 12) - 1][..3]),
                    Some('%') => out.push('%'),
                    Some(other) => {
                        out.push('%');
                        out.push(other);
                    }
                    None => out.push('%'),
                }
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn n(x: f64) -> String {
        let mut s = String::new();
        number_text(x, false, &mut s);
        s
    }

    #[test]
    fn numbers_read_back_and_have_no_surprise_exponents() {
        assert_eq!(n(710.49), "710.49");
        assert_eq!(n(1_000_000.0), "1000000");
        assert_eq!(n(0.1 + 0.2), "0.30000000000000004");
        assert_eq!(n(-0.0), "0");
        assert_eq!(n(1e20), "100000000000000000000");
        assert_eq!(n(1e21), "1e21");
        assert_eq!(n(0.000_001), "0.000001");
        assert_eq!(n(1e-10), "1e-10");
        for x in [12.5, -3.25, 1e15 + 1.0, 123_456_789.123_456_79, f64::MAX, f64::MIN_POSITIVE] {
            assert_eq!(n(x).parse::<f64>().unwrap(), x);
        }
    }

    fn d(x: f64, f: &DateFormat) -> String {
        let mut s = String::new();
        date_text(x, false, f, &mut s);
        s
    }

    #[test]
    fn dates() {
        assert_eq!(d(46327.0, &DateFormat::Iso), "2026-11-01");
        assert_eq!(d(46327.5, &DateFormat::Iso), "2026-11-01 12:00:00");
        assert_eq!(d(0.75, &DateFormat::Iso), "18:00:00");
        assert_eq!(d(46327.0, &DateFormat::custom("%e %b %Y, %d/%m/%y %H:%M:%S 100%%")), "1 Nov 2026, 01/11/26 00:00:00 100%");
        assert_eq!(d(46327.0, &DateFormat::custom("%B %q")), "November %q");
    }
}
