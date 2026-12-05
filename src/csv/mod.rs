//! CSV and tab-separated text: reading it into a [`Workbook`](crate::Workbook) and writing any range
//! back out. See the [CSV chapter of the guide](crate::guide::csv).
//!
//! A CSV file has no sheets, no formats and no types, so reading builds a one-sheet workbook whose
//! cells are guessed from the text (see [`CsvOptions::infer_types`]). It is held whole in memory, like
//! an `.xls`, and read through the same [`rows`](crate::Workbook::rows) and
//! [`range`](crate::Workbook::range).

mod decode;
mod infer;
mod parse;
mod read;
mod write;

pub(crate) use read::{open_auto, read_csv, sheet_name_from_stem};
pub(crate) use write::emit;

use crate::error::{Error, Result};

/// How the bytes of a CSV file are turned into text. Set with [`CsvOptions::encoding`].
///
/// ```
/// use excel::{CsvEncoding, CsvOptions, Workbook};
///
/// // "Café;12,50" saved by an old Windows program: Windows-1252, one byte for the é.
/// let bytes = b"Name;Price\nCaf\xE9;12,50\n";
/// let opts = CsvOptions::new().encoding(CsvEncoding::Windows1252).decimal_comma(true);
/// let book = Workbook::from_csv(bytes, &opts)?;
/// let range = book.range("Sheet1")?;
/// assert_eq!(range.get(1, 0).as_str(), Some("Café"));
/// assert_eq!(range.get(1, 1).as_f64(), Some(12.5));
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[non_exhaustive]
pub enum CsvEncoding {
    /// Work it out: a byte order mark says UTF-8, UTF-16 little endian or UTF-16 big endian; with
    /// none, valid UTF-8 is UTF-8, and anything else is read as Windows-1252. This is the default.
    #[default]
    Auto,
    /// UTF-8, with or without a byte order mark. Bytes that are not valid UTF-8 are an
    /// [`Error::Invalid`].
    Utf8,
    /// UTF-16, little endian (what Excel's "Unicode Text" saves), with or without a byte order mark.
    Utf16Le,
    /// UTF-16, big endian, with or without a byte order mark.
    Utf16Be,
    /// Windows-1252, the Western European code page older Windows programs save as. Every byte
    /// means something, so this never fails.
    Windows1252,
}

/// How to read CSV text. Build one with [`CsvOptions::new`] and the setters; the defaults suit most
/// files.
///
/// | Setting | Default |
/// | --- | --- |
/// | [`delimiter`](CsvOptions::delimiter) | worked out from the first lines: `,` `;` tab or `\|` |
/// | [`quote`](CsvOptions::quote) | `"` |
/// | [`infer_types`](CsvOptions::infer_types) | on |
/// | [`decimal_comma`](CsvOptions::decimal_comma) | off |
/// | [`encoding`](CsvOptions::encoding) | [`CsvEncoding::Auto`] |
///
/// ```
/// use excel::{CsvOptions, Workbook};
///
/// let opts = CsvOptions::new().delimiter(b';').infer_types(false);
/// let book = Workbook::from_csv("id;qty\n007;5\n", &opts)?;
/// // With inference off, everything is text.
/// assert_eq!(book.range("Sheet1")?.get(1, 1).as_str(), Some("5"));
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CsvOptions {
    pub(crate) delimiter: Option<u8>,
    pub(crate) quote: u8,
    pub(crate) infer_types: bool,
    pub(crate) decimal_comma: bool,
    pub(crate) encoding: CsvEncoding,
}

impl Default for CsvOptions {
    fn default() -> Self {
        CsvOptions { delimiter: None, quote: b'"', infer_types: true, decimal_comma: false, encoding: CsvEncoding::Auto }
    }
}

impl CsvOptions {
    /// The default options.
    pub fn new() -> Self {
        Self::default()
    }

    /// Fixes the field separator, instead of working it out. It must be a single ASCII character that
    /// is not a quote or a line break; anything else is an [`Error::Invalid`] when the file is read.
    pub fn delimiter(mut self, delimiter: u8) -> Self {
        self.delimiter = Some(delimiter);
        self
    }

    /// Works out the separator from the first lines (the default). It looks at `,` `;` tab and `|`,
    /// counting fields the way the reader does, so a separator inside quotes does not count, and picks
    /// the one that gives the same number of fields on every line. With no clear winner it uses a comma.
    pub fn auto_delimiter(mut self) -> Self {
        self.delimiter = None;
        self
    }

    /// The quote character, `"` by default. It must be ASCII and differ from the delimiter.
    pub fn quote(mut self, quote: u8) -> Self {
        self.quote = quote;
        self
    }

    /// Whether to turn text into numbers, booleans and dates (the default). Off, every non-empty
    /// field is text. See [the CSV chapter](crate::guide::csv) for exactly what is recognised.
    pub fn infer_types(mut self, on: bool) -> Self {
        self.infer_types = on;
        self
    }

    /// Reads `12,50` as the number 12.5, the way a South African or European Excel writes it. Off by
    /// default, when only the point is a decimal separator. A file that uses commas this way must not
    /// also use a comma as its delimiter, so this needs `;` or another delimiter ([`Error::Invalid`]
    /// if you fix the delimiter to a comma).
    pub fn decimal_comma(mut self, on: bool) -> Self {
        self.decimal_comma = on;
        self
    }

    /// How the bytes are decoded to text; [`CsvEncoding::Auto`] by default.
    pub fn encoding(mut self, encoding: CsvEncoding) -> Self {
        self.encoding = encoding;
        self
    }

    pub(crate) fn validate(&self) -> Result<()> {
        check_chars(self.delimiter, self.quote)?;
        if self.decimal_comma && self.delimiter == Some(b',') {
            return Err(Error::Invalid("a comma cannot be both the delimiter and the decimal separator".into()));
        }
        Ok(())
    }
}

fn check_chars(delimiter: Option<u8>, quote: u8) -> Result<()> {
    let bad = |b: u8| !b.is_ascii() || matches!(b, b'\r' | b'\n') || b == 0;
    if let Some(d) = delimiter {
        if bad(d) {
            return Err(Error::Invalid("the CSV delimiter must be one ASCII character that is not a line break".into()));
        }
        if d == quote {
            return Err(Error::Invalid("the CSV delimiter and quote must be different characters".into()));
        }
    }
    if bad(quote) {
        return Err(Error::Invalid("the CSV quote must be one ASCII character that is not a line break".into()));
    }
    Ok(())
}

/// The line break written after each row. Set with [`CsvWriteOptions::line_ending`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[non_exhaustive]
pub enum LineEnding {
    /// `\r\n`, as RFC 4180 and Excel write it. The default.
    #[default]
    CrLf,
    /// `\n`, as Unix tools write it.
    Lf,
}

/// Which fields get quote marks when writing. Set with [`CsvWriteOptions::quoting`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[non_exhaustive]
pub enum CsvQuoting {
    /// Only where needed: a field holding the delimiter, a quote, or a line break. Text that this
    /// crate would read back as a number, boolean or date (`"007"` is fine, `"12"` is not) is quoted
    /// too, so a file read back with [`Workbook::from_csv`](crate::Workbook::from_csv) keeps it as
    /// text. The default.
    #[default]
    Minimal,
    /// Every text value, and nothing else: numbers, dates and booleans stay bare.
    Text,
    /// Every field, empty ones and numbers included. This crate reads a quoted field back as text.
    Always,
}

/// How dates are written. Set with [`CsvWriteOptions::date_format`].
///
/// ```
/// use excel::{CsvWriteOptions, DateFormat, Workbook, write};
///
/// let mut w = write::Workbook::new();
/// let when = w.add_format(write::Format::new().num_format("yyyy-mm-dd"));
/// let id = w.add_sheet("S")?;
/// w.sheet(id).write(0, 0, write::CellValue::Date(excel::date::serial(2026, 11, 1)), Some(when))?;
/// let book = Workbook::from_bytes(w.to_bytes()?)?;
/// let range = book.range("S")?;
///
/// assert_eq!(range.to_csv(&CsvWriteOptions::new()), "2026-11-01\r\n");
/// let sa = CsvWriteOptions::new().date_format(DateFormat::custom("%d/%m/%Y"));
/// assert_eq!(range.to_csv(&sa), "01/11/2026\r\n");
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone, PartialEq, Eq, Default)]
#[non_exhaustive]
pub enum DateFormat {
    /// `2026-11-01`, and `2026-11-01 08:30:00` when there is a time of day (with a fraction of a
    /// second only if there is one). A time with no date (a serial below 1) is `08:30:00`. The default.
    #[default]
    Iso,
    /// Your own pattern, used for dates and date-times alike (the time fields are zero for a whole
    /// day). It understands `%Y` (2026), `%y` (26), `%m` (11), `%d` (01), `%H` (24-hour), `%M`
    /// (minutes), `%S` (seconds), `%b` (Nov), `%B` (November), `%e` (day without a leading zero)
    /// and `%%`; anything else is copied as it is.
    Custom(String),
}

impl DateFormat {
    /// A [`Custom`](DateFormat::Custom) pattern.
    pub fn custom(pattern: &str) -> Self {
        DateFormat::Custom(pattern.to_string())
    }
}

/// How to write CSV text: for [`Range::to_csv`](crate::Range::to_csv),
/// [`Range::write_csv`](crate::Range::write_csv) and the CSV methods of
/// [`write::Workbook`](crate::write::Workbook). The defaults give RFC 4180 CSV: commas, `"` quotes
/// where needed, CRLF line ends, ISO dates, no byte order mark.
///
/// | Setting | Default |
/// | --- | --- |
/// | [`delimiter`](CsvWriteOptions::delimiter) | `,` |
/// | [`quote`](CsvWriteOptions::quote) | `"` |
/// | [`quoting`](CsvWriteOptions::quoting) | [`CsvQuoting::Minimal`] |
/// | [`line_ending`](CsvWriteOptions::line_ending) | [`LineEnding::CrLf`] |
/// | [`bom`](CsvWriteOptions::bom) | off |
/// | [`date_format`](CsvWriteOptions::date_format) | [`DateFormat::Iso`] |
/// | [`decimal_comma`](CsvWriteOptions::decimal_comma) | off |
/// | [`guard_formulas`](CsvWriteOptions::guard_formulas) | off |
///
/// **For Excel**, use [`CsvWriteOptions::for_excel`]: Excel reads a CSV as the old Windows code page
/// unless the file starts with a UTF-8 byte order mark, so anything outside plain English letters
/// (`é`, `ñ`, `€`, emoji) turns into rubbish without one.
///
/// ```
/// use excel::{CsvWriteOptions, Workbook};
///
/// let book = Workbook::from_csv("Item,Note\nPen,\"blue, fine\"\n", &Default::default())?;
/// let range = book.range("Sheet1")?;
/// assert_eq!(range.to_csv(&CsvWriteOptions::new()), "Item,Note\r\nPen,\"blue, fine\"\r\n");
/// assert!(range.to_csv(&CsvWriteOptions::for_excel()).starts_with('\u{FEFF}'));
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CsvWriteOptions {
    pub(crate) delimiter: u8,
    pub(crate) quote: u8,
    pub(crate) quoting: CsvQuoting,
    pub(crate) line_ending: LineEnding,
    pub(crate) bom: bool,
    pub(crate) date_format: DateFormat,
    pub(crate) decimal_comma: bool,
    pub(crate) guard_formulas: bool,
}

impl Default for CsvWriteOptions {
    fn default() -> Self {
        CsvWriteOptions {
            delimiter: b',',
            quote: b'"',
            quoting: CsvQuoting::Minimal,
            line_ending: LineEnding::CrLf,
            bom: false,
            date_format: DateFormat::Iso,
            decimal_comma: false,
            guard_formulas: false,
        }
    }
}

impl CsvWriteOptions {
    /// The default options.
    pub fn new() -> Self {
        Self::default()
    }

    /// The default options plus a UTF-8 byte order mark, which Excel needs to read non-English text
    /// correctly. Where Excel uses a decimal comma (South Africa among them) it also expects `;`
    /// between fields: add `.delimiter(b';').decimal_comma(true)`.
    pub fn for_excel() -> Self {
        Self::default().bom(true)
    }

    /// The field separator: `,` by default, or `;`, a tab (`b'\t'`), `|`. It must be one ASCII
    /// character that is not a line break or the quote.
    pub fn delimiter(mut self, delimiter: u8) -> Self {
        self.delimiter = delimiter;
        self
    }

    /// The quote character, `"` by default.
    pub fn quote(mut self, quote: u8) -> Self {
        self.quote = quote;
        self
    }

    /// Which fields are quoted; [`CsvQuoting::Minimal`] by default.
    pub fn quoting(mut self, quoting: CsvQuoting) -> Self {
        self.quoting = quoting;
        self
    }

    /// The line break after each row, CRLF by default.
    pub fn line_ending(mut self, line_ending: LineEnding) -> Self {
        self.line_ending = line_ending;
        self
    }

    /// Starts the output with a UTF-8 byte order mark (`EF BB BF`). Off by default, because other
    /// programs show it as a stray character; **turn it on for anything Excel will open**, or use
    /// [`for_excel`](CsvWriteOptions::for_excel). In the `String` of
    /// [`Range::to_csv`](crate::Range::to_csv) it is the character `U+FEFF`.
    pub fn bom(mut self, on: bool) -> Self {
        self.bom = on;
        self
    }

    /// How dates are written; ISO by default.
    pub fn date_format(mut self, format: DateFormat) -> Self {
        self.date_format = format;
        self
    }

    /// Writes numbers with a decimal comma (`12,5`). Use it with a `;` delimiter; with a comma
    /// delimiter such numbers are quoted.
    pub fn decimal_comma(mut self, on: bool) -> Self {
        self.decimal_comma = on;
        self
    }

    /// Defends against CSV injection (formula injection). When on, text that starts with `=`, `+`,
    /// `-`, `@`, a tab or a carriage return gets a `'` put in front, so a spreadsheet program shows
    /// it as text instead of running it as a formula. Off by default, because it changes your data:
    /// the `'` is really there when the file is read back. Numbers are never touched, so a
    /// negative number stays a number. Turn it on when the text came from users and the file is for
    /// someone to open in Excel.
    pub fn guard_formulas(mut self, on: bool) -> Self {
        self.guard_formulas = on;
        self
    }

    /// Checks the settings: the delimiter and quote must be ASCII, not line breaks, and different.
    /// [`Range::write_csv`](crate::Range::write_csv) and the others return this error;
    /// [`Range::to_csv`](crate::Range::to_csv) panics on it, so check options that come from a user
    /// first.
    ///
    /// ```
    /// use excel::CsvWriteOptions;
    /// assert!(CsvWriteOptions::new().validate().is_ok());
    /// assert!(CsvWriteOptions::new().delimiter(b'"').validate().is_err()); // same as the quote
    /// ```
    pub fn validate(&self) -> Result<()> {
        check_chars(Some(self.delimiter), self.quote)
    }
}
