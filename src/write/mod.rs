//! Writing new workbooks.
//!
//! [`Workbook`] builds a new `.xlsx`: add sheets with [`Workbook::add_sheet`], write cells into the
//! [`Worksheet`] it gives back, then [`save`](Workbook::save) or take the [`to_bytes`](Workbook::to_bytes).
//! Formats ([`Format`]) say how cells look. Tables, formulas, conditional formatting, data validation,
//! hyperlinks, notes, rich text, pictures and charts are methods on the sheet. The
//! [writing chapter](crate::guide::writing) of the guide covers each of them.
//!
//! This writer starts from nothing. To change a workbook that already exists, use
//! [`Editor`](crate::Editor).
//!
//! ```no_run
//! use excel::write::{Format, Workbook};
//! let mut book = Workbook::new();
//! let money = book.add_format(Format::new().num_format("#,##0.00"));
//! let sheet = book.add_sheet("Data")?;
//! book.sheet(sheet).write(0, 0, "Amount", None)?.write(1, 0, 710.49, Some(money))?;
//! book.sheet(sheet).formula(2, 0, "=SUM(A2:A2)", Some(money), 710.49)?;
//! book.save("out.xlsx")?;
//! # Ok::<(), excel::Error>(())
//! ```
//!
//! The same, built in memory and read back:
//!
//! ```
//! use excel::write::{Format, Workbook};
//!
//! let mut book = Workbook::new();
//! let money = book.add_format(Format::new().num_format("#,##0.00"));
//! let sheet = book.add_sheet("Data")?;
//! book.sheet(sheet).write(0, 0, "Amount", None)?.write(1, 0, 710.49, Some(money))?;
//! let bytes = book.to_bytes()?;
//!
//! let read = excel::Workbook::from_bytes(bytes)?;
//! assert_eq!(read.range("Data")?.get(1, 0).as_f64(), Some(710.49));
//! # Ok::<(), excel::Error>(())
//! ```

mod biff8;
mod chart;
mod csv_out;
mod drawing;
mod features;
mod format;
mod image;
mod page;
mod sheet;
mod sparkline;

use std::path::Path;

pub use chart::{Chart, ChartKind, Grouping, Legend, Series};
pub use features::{Hyperlink, Note};
pub use format::{Align, BorderStyle, Color, Format, FormatId, VAlign};
pub use image::{Image, ImageFormat};
pub use page::Paper;
pub(crate) use sheet::{Cached, CellRec, Data};
pub use sheet::{CellValue, DataValidation, Rule, Table, TableColumn, Worksheet};
pub(crate) use sheet::{overlaps, valid_table_name};
pub use sparkline::{SparklineKind, Sparklines};

use crate::error::{Error, Result};
use crate::escape::{escape, escape_into};
use crate::zip::{Chunk, Item, NewPart, deflate_piece, par_map, write_package};
use sheet::{Prepared, render_head, render_rows, render_tail};

/// A sheet in the workbook, by position, given by [`Workbook::add_sheet`]. Pass it to
/// [`Workbook::sheet`] to write into the sheet, and to [`Workbook::set_active`] and
/// [`Workbook::define_sheet_name`]. It only means something to the workbook that made it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SheetId(usize);

/// A workbook being written.
///
/// Add sheets, write cells, and save once. Everything is kept in memory until [`save`](Workbook::save)
/// or [`to_bytes`](Workbook::to_bytes), which build the file (on every core, for big sheets) and
/// check it against Excel's rules first. A workbook can be written **once**; build another to write
/// again.
///
/// This is the writer. To read a workbook use [`excel::Workbook`](crate::Workbook), and to change an
/// existing file use [`Editor`](crate::Editor).
///
/// ```
/// use excel::write::{Format, Workbook};
///
/// let mut book = Workbook::new();
/// book.set_title("Sales").set_author("Example Ltd");
/// let bold = book.add_format(Format::new().bold());
/// let id = book.add_sheet("Sales")?;
/// let sheet = book.sheet(id);
/// sheet.write(0, 0, "Region", Some(bold))?;
/// sheet.write(1, 0, "North", None)?;
/// let bytes = book.to_bytes()?;
/// assert!(bytes.starts_with(b"PK"));
/// # Ok::<(), excel::Error>(())
/// ```
pub struct Workbook {
    sheets: Vec<Worksheet>,
    styles: format::Styles,
    names: Vec<(String, String, Option<usize>)>,
    title: Option<String>,
    author: Option<String>,
    company: Option<String>,
    active: usize,
    level: u32,
    share_formulas: bool,
    written: bool,
    /// When the file says it was made (seconds since 1970, UTC); `None` is now.
    made_at: Option<u64>,
}

impl Default for Workbook {
    fn default() -> Self {
        Self::new()
    }
}

const METADATA: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>"#;

const THEME: &str = include_str!("../../data/theme1.xml");

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// Cells per chunk of sheet XML built on one core.
const CELLS_PER_CHUNK: usize = 10_000;

impl Workbook {
    /// An empty workbook: no sheets, default format, compression level 6, shared formulas on.
    pub fn new() -> Self {
        Workbook {
            sheets: Vec::new(),
            styles: format::Styles::new(),
            names: Vec::new(),
            title: None,
            author: None,
            company: None,
            active: 0,
            level: 6,
            share_formulas: true,
            written: false,
            made_at: None,
        }
    }

    /// Adds a worksheet at the end and gives its [`SheetId`].
    ///
    /// The name must be 1 to 31 characters, none of `[ ] : * ? / \`, control characters, and must
    /// not start or end with an apostrophe. Names are unique ignoring case.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for a name that breaks those rules or is already used.
    ///
    /// ```
    /// let mut book = excel::write::Workbook::new();
    /// let first = book.add_sheet("Summary")?;
    /// assert!(book.add_sheet("summary").is_err()); // same name, ignoring case
    /// assert!(book.add_sheet("a/b").is_err()); // `/` is not allowed
    /// assert!(book.add_sheet(&"x".repeat(32)).is_err()); // too long
    /// # let _ = first;
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn add_sheet(&mut self, name: &str) -> Result<SheetId> {
        if name.is_empty()
            || name.encode_utf16().count() > 31
            || name.chars().any(char::is_control)
            || name.contains(['[', ']', ':', '*', '?', '/', '\\'])
            || name.starts_with('\'')
            || name.ends_with('\'')
        {
            return Err(Error::Invalid(format!("{name:?} cannot be a sheet name (1 to 31 characters, none of [ ] : * ? / \\)")));
        }
        if self.sheets.iter().any(|s| s.name.to_lowercase() == name.to_lowercase()) {
            return Err(Error::Invalid(format!("there is already a sheet called {name:?}")));
        }
        self.sheets.push(Worksheet::new(name.to_string()));
        Ok(SheetId(self.sheets.len() - 1))
    }

    /// The sheet to write into, for an id from [`add_sheet`](Workbook::add_sheet).
    ///
    /// # Panics
    ///
    /// If the id did not come from this workbook.
    pub fn sheet(&mut self, id: SheetId) -> &mut Worksheet {
        &mut self.sheets[id.0]
    }

    /// Registers a format and returns the id cells use. The same format twice gives the same id.
    /// Limits on font names and number formats are checked when the workbook is saved.
    pub fn add_format(&mut self, format: Format) -> FormatId {
        self.styles.add(format)
    }

    /// The format behind an id.
    ///
    /// # Panics
    ///
    /// If the id did not come from this workbook.
    pub fn format(&self, id: FormatId) -> &Format {
        self.styles.get(id)
    }

    /// Defines a workbook name, such as `PeopleList` → `='Team'!$F$2:$F$26` (Formulas, Name Manager).
    /// `refers_to` is a formula as you would type it, usually a range. Use it in formulas and as the
    /// source of a [dropdown](DataValidation::list_from). The name is not checked against Excel's naming
    /// rules.
    ///
    /// ```
    /// let mut book = excel::write::Workbook::new();
    /// book.add_sheet("Team")?;
    /// book.define_name("PeopleList", "='Team'!$F$2:$F$26");
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn define_name(&mut self, name: &str, refers_to: &str) -> &mut Self {
        self.names.push((name.to_string(), crate::formula::to_file(refers_to, None).text, None));
        self
    }

    /// Defines a name local to one sheet: it is only visible on that sheet.
    pub fn define_sheet_name(&mut self, sheet: SheetId, name: &str, refers_to: &str) -> &mut Self {
        self.names.push((name.to_string(), crate::formula::to_file(refers_to, None).text, Some(sheet.0)));
        self
    }

    /// The sheet that opens first. The first sheet, if you never call this.
    pub fn set_active(&mut self, sheet: SheetId) -> &mut Self {
        self.active = sheet.0;
        self
    }

    /// Document title (File › Info, Properties).
    pub fn set_title(&mut self, title: &str) -> &mut Self {
        self.title = Some(title.to_string());
        self
    }

    /// Document author (File › Info, Properties).
    pub fn set_author(&mut self, author: &str) -> &mut Self {
        self.author = Some(author.to_string());
        self
    }

    /// Company (File › Info).
    pub fn set_company(&mut self, company: &str) -> &mut Self {
        self.company = Some(company.to_string());
        self
    }

    /// The moment the file says it was made and last changed (UTC), instead of now: the document
    /// properties and the date on every part of the package. With it, writing the same workbook twice
    /// gives the same bytes, so a program that rewrites a report can tell whether anything changed and a
    /// sync client has nothing to upload. Dates before 1980 are stored as 1980 inside the package, as
    /// ZIP cannot hold earlier ones.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for a date or time that does not exist, or a year before 1970.
    ///
    /// ```
    /// let make = || -> excel::Result<Vec<u8>> {
    ///     let mut book = excel::write::Workbook::new();
    ///     book.add_sheet("S")?;
    ///     book.set_made_at(2026, 12, 1, 0, 0, 0)?;
    ///     book.to_bytes()
    /// };
    /// assert_eq!(make()?, make()?);
    /// assert!(excel::write::Workbook::new().set_made_at(2026, 2, 30, 0, 0, 0).is_err());
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn set_made_at(&mut self, year: i32, month: u32, day: u32, hour: u32, minute: u32, second: u32) -> Result<&mut Self> {
        let days = crate::date::days_from_civil(i64::from(year), month, day);
        let valid = year >= 1970
            && (1..=12).contains(&month)
            && crate::date::civil_from_days(days) == (i64::from(year), month, day)
            && hour < 24
            && minute < 60
            && second < 60;
        if !valid {
            return Err(Error::Invalid(format!(
                "{year:04}-{month:02}-{day:02} {hour:02}:{minute:02}:{second:02} is not a moment a workbook can be dated"
            )));
        }
        self.made_at = Some(days as u64 * 86_400 + u64::from(hour) * 3600 + u64::from(minute) * 60 + u64::from(second));
        Ok(self)
    }

    /// Compression level 1 (fastest) to 9 (smallest); anything outside is brought into line. The
    /// default is 6, as Excel uses.
    pub fn set_compression(&mut self, level: u32) -> &mut Self {
        self.level = level.clamp(1, 9);
        self
    }

    /// Store a run of identical formulas down a column once (Excel's shared formulas). On by default:
    /// it makes files smaller and faster to open. Formulas with table references are never shared,
    /// since Excel refuses them.
    pub fn set_shared_formulas(&mut self, on: bool) -> &mut Self {
        self.share_formulas = on;
        self
    }

    /// What Excel would repair the file for, found before anything is written.
    fn check(&self) -> Result<()> {
        if !self.sheets.is_empty() && self.sheets.iter().all(|s| s.hidden) {
            return Err(Error::Invalid("every sheet is hidden; Excel needs one that shows".into()));
        }
        // Table names are workbook-wide and not case sensitive.
        let mut tables = std::collections::HashSet::new();
        for t in self.sheets.iter().flat_map(|s| &s.tables) {
            if !tables.insert(t.name.to_lowercase()) {
                return Err(Error::Invalid(format!("there is more than one table called {:?}", t.name)));
            }
        }
        self.styles.check()
    }

    /// Writes the workbook to a file, replacing it if it exists.
    ///
    /// This writes straight to `path`: if the process dies half way you can be left with a partial
    /// file. A workbook can be written once; see [`to_bytes`](Workbook::to_bytes). If someone may have
    /// the file open in Excel, check [`is_open_in_excel`](crate::is_open_in_excel) first.
    ///
    /// # Errors
    ///
    /// Those of [`to_bytes`](Workbook::to_bytes), and [`Error::Io`] if the file cannot be written.
    ///
    /// ```no_run
    /// let mut book = excel::write::Workbook::new();
    /// book.add_sheet("Data")?;
    /// book.save("report.xlsx")?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn save(&mut self, path: impl AsRef<Path>) -> Result<()> {
        crate::edit::save_atomically(path.as_ref(), &self.to_bytes()?)
    }

    /// Writes the workbook to a file, encrypted so that Excel asks for `password` to open it. See
    /// [`to_bytes_with_password`](Workbook::to_bytes_with_password).
    ///
    /// # Errors
    ///
    /// Those of [`to_bytes_with_password`](Workbook::to_bytes_with_password), and [`Error::Io`] if the
    /// file cannot be written.
    ///
    /// ```no_run
    /// let mut book = excel::write::Workbook::new();
    /// book.add_sheet("Data")?;
    /// book.save_with_password("report.xlsx", "a password")?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    #[cfg(feature = "encryption")]
    pub fn save_with_password(&mut self, path: impl AsRef<Path>, password: &str) -> Result<()> {
        crate::edit::save_atomically(path.as_ref(), &self.to_bytes_with_password(password)?)
    }

    /// The workbook as `.xlsx` bytes encrypted with a password (the Agile scheme of Excel 2010 and
    /// later: AES-256, SHA-512). Excel and this crate's
    /// [`Workbook::from_bytes_with_password`](crate::Workbook::from_bytes_with_password) open it with
    /// the password. This is file encryption, not sheet protection.
    ///
    /// The password is 1 to 255 characters. Like [`to_bytes`](Workbook::to_bytes), a workbook can be
    /// written once.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for an empty password or one over 255 characters, and those of
    /// [`to_bytes`](Workbook::to_bytes).
    ///
    /// ```
    /// let mut book = excel::write::Workbook::new();
    /// book.add_sheet("Data")?;
    /// let bytes = book.to_bytes_with_password("a password")?;
    /// let back = excel::Workbook::from_bytes_with_password(bytes, "a password")?;
    /// assert_eq!(back.sheet_names(), ["Data"]);
    /// # Ok::<(), excel::Error>(())
    /// ```
    #[cfg(feature = "encryption")]
    pub fn to_bytes_with_password(&mut self, password: &str) -> Result<Vec<u8>> {
        // Refuse a bad password before the workbook is used up by writing it.
        crate::crypto::check_password(password)?;
        crate::crypto::encrypt(&self.to_bytes()?, password)
    }

    /// Writes the workbook to a file in the given format, replacing it if it exists. See
    /// [`to_bytes_as`](Workbook::to_bytes_as).
    ///
    /// # Errors
    ///
    /// Those of [`to_bytes_as`](Workbook::to_bytes_as), and [`Error::Io`] if the file cannot be written.
    pub fn save_as(&mut self, path: impl AsRef<Path>, format: crate::FileFormat) -> Result<()> {
        crate::edit::save_atomically(path.as_ref(), &self.to_bytes_as(format)?)
    }

    /// The workbook as bytes of the given format. [`FileFormat::Xlsx`](crate::FileFormat::Xlsx) is the
    /// same as [`to_bytes`](Workbook::to_bytes). [`FileFormat::Ods`](crate::FileFormat::Ods)
    /// writes an OpenDocument spreadsheet; see [Old and odd files](crate::guide::old_and_odd_files).
    ///
    /// # Errors
    ///
    /// Those of [`to_bytes`](Workbook::to_bytes), and [`Error::Unsupported`] for a format that cannot be
    /// written, or that cannot hold something this workbook uses.
    ///
    /// [`FileFormat::Csv`](crate::FileFormat::Csv) writes the one sheet of a workbook that has one, with
    /// the default [`CsvWriteOptions`](crate::CsvWriteOptions): values only, no formats. With more than
    /// one sheet it is an error; pick the sheet with [`sheet_to_csv_bytes`](Workbook::sheet_to_csv_bytes),
    /// which also takes the options.
    pub fn to_bytes_as(&mut self, format: crate::FileFormat) -> Result<Vec<u8>> {
        match format {
            crate::FileFormat::Xlsx => self.to_bytes(),
            crate::FileFormat::Csv => self.single_sheet_csv(),
            crate::FileFormat::Ods => {
                if self.sheets.is_empty() {
                    self.add_sheet("Sheet1")?;
                }
                if self.written {
                    return Err(Error::Unsupported("this workbook has already been written; build another to write again".into()));
                }
                self.check()?;
                for ws in &mut self.sheets {
                    ws.finish_features()?;
                }
                let styles = &self.styles;
                let bytes = crate::ods::write::to_bytes(crate::ods::write::Input {
                    sheets: &self.sheets,
                    format: &|id| styles.get(FormatId(id)),
                    names: &self.names,
                    title: self.title.as_deref(),
                    author: self.author.as_deref(),
                    active: self.active,
                    level: self.level,
                })?;
                self.written = true;
                Ok(bytes)
            }
            crate::FileFormat::Xls => biff8::to_bytes(self),
            other => Err(Error::Unsupported(format!("writing {other:?} files is not supported"))),
        }
    }

    /// The workbook as `.xlsx` bytes: for an HTTP response, a database, or a test.
    ///
    /// Everything is checked against Excel's rules first, so a problem is an error here and not a
    /// file Excel has to repair. A workbook with no sheets gets one called `Sheet1`. Writing hands the
    /// cells over to the file, so a workbook can be written **once**: a second call gives
    /// [`Error::Unsupported`]. A workbook that was refused can be fixed and written again.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for what Excel would repair the file for: every sheet hidden, two tables
    /// with one name, overlapping merges, a merge or filter over a table, over-long validation or
    /// format text, and the like (see the [limits chapter](crate::guide::limits));
    /// [`Error::Unsupported`] if it was already written or the package would pass 4 GB or 65,535 parts.
    ///
    /// ```
    /// let mut book = excel::write::Workbook::new();
    /// let bytes = book.to_bytes()?; // no sheets, so it gets "Sheet1"
    /// assert_eq!(excel::Workbook::from_bytes(bytes)?.sheet_names(), ["Sheet1"]);
    /// assert!(book.to_bytes().is_err()); // already written
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn to_bytes(&mut self) -> Result<Vec<u8>> {
        if self.sheets.is_empty() {
            self.add_sheet("Sheet1")?;
        }
        let share = self.share_formulas;
        // Writing hands the cells over to the file, so a second write would come out empty.
        if self.written {
            return Err(Error::Unsupported("this workbook has already been written; build another to write again".into()));
        }
        self.check()?;
        for ws in &mut self.sheets {
            ws.finish_features()?;
        }
        self.written = true;
        // 1. Each sheet: sorted cells, table cells, translated formulas.
        let mut prepared: Vec<Prepared> = Vec::new();
        for ws in &mut self.sheets {
            if ws.links.iter().any(|l| l.default_style) {
                let id = self.styles.add(features::link_format());
                for l in ws.links.iter().filter(|l| l.default_style) {
                    ws.cells[l.cell].style = id.0;
                }
            }
            let (cells, roles, shared, formulas) = ws.prepare(share);
            let mut empty_rows: Vec<u32> = ws.rows.keys().copied().filter(|r| cells.binary_search_by(|c| c.row.cmp(r)).is_err()).collect();
            empty_rows.sort_unstable();
            // The last check before rows are written: each cell once, in row and column order, and no
            // row both with cells and empty. (Sorting and merging above make this so.)
            if !cells.windows(2).all(|w| (w[0].row, w[0].col) < (w[1].row, w[1].col)) || !empty_rows.windows(2).all(|w| w[0] < w[1]) {
                return Err(Error::Invalid(format!("the cells of sheet {:?} are not in row and column order", ws.name)));
            }
            prepared.push(Prepared {
                empty_rows,
                cells,
                sst: Vec::new(),
                rich_sst: Vec::new(),
                formulas,
                roles,
                shared,
                dxf_of_conditional: Vec::new(),
                table_rels: Vec::new(),
                rels: features::SheetRels::default(),
                link_rids: Vec::new(),
                legacy_rid: None,
                drawing_rel: None,
            });
        }
        // 2. The shared string table, in first-use order.
        let mut sst: Vec<SstItem<'_>> = Vec::new();
        let mut sst_ids: foldhash::HashMap<&str, u32> = foldhash::HashMap::default();
        // One sheet's texts are distinct already, so they need no look-up.
        let one_sheet = self.sheets.len() == 1;
        for (ws, p) in self.sheets.iter().zip(prepared.iter_mut()) {
            let mut map = vec![u32::MAX; ws.texts.len()];
            let mut rich_map = vec![u32::MAX; ws.rich.len()];
            for c in &p.cells {
                match c.data() {
                    Data::Text(id) if map[id as usize] == u32::MAX => {
                        let text: &str = ws.texts.get(id);
                        map[id as usize] = if one_sheet {
                            sst.push(SstItem::Plain(text));
                            sst.len() as u32 - 1
                        } else {
                            *sst_ids.entry(text).or_insert_with(|| {
                                sst.push(SstItem::Plain(text));
                                sst.len() as u32 - 1
                            })
                        };
                    }
                    // Rich strings are kept as they are, one entry each.
                    Data::Rich(id) if rich_map[id as usize] == u32::MAX => {
                        sst.push(SstItem::Rich(&ws.rich[id as usize]));
                        rich_map[id as usize] = sst.len() as u32 - 1;
                    }
                    _ => {}
                }
            }
            p.sst = map;
            p.rich_sst = rich_map;
        }
        // 3. Differential formats: conditional formats, then table columns.
        let mut dxfs: Vec<Format> = Vec::new();
        let dxf_id = |f: &Format, dxfs: &mut Vec<Format>| -> u32 {
            match dxfs.iter().position(|d| d == f) {
                Some(i) => i as u32,
                None => {
                    dxfs.push(f.clone());
                    dxfs.len() as u32 - 1
                }
            }
        };
        let mut table_dxfs: Vec<Vec<Option<u32>>> = Vec::new();
        for ws in &self.sheets {
            for t in &ws.tables {
                table_dxfs.push(t.columns.iter().map(|c| c.format.map(|f| dxf_id(self.styles.get(f), &mut dxfs))).collect());
            }
        }
        for (ws, p) in self.sheets.iter().zip(prepared.iter_mut()) {
            p.dxf_of_conditional = ws.conditional.iter().map(|cf| dxf_id(&cf.format, &mut dxfs)).collect();
        }
        // 4. Parts.
        let mut parts: Vec<NewPart> = Vec::new();
        let mut overrides: Vec<(String, &str)> = Vec::new();
        let mut table_no = 0usize;
        let mut note_sheets = 0usize;
        let mut next_block = 1usize;
        let (mut drawing_no, mut chart_no) = (0usize, 0usize);
        let mut media = drawing::Media::default();
        let any_dynamic = prepared.iter().any(|p| p.cells.iter().any(|c| matches!(c.data(), Data::Formula { dynamic: true, .. })));
        for (i, (ws, p)) in self.sheets.iter().zip(prepared.iter_mut()).enumerate() {
            for t in &ws.tables {
                table_no += 1;
                let rid = p.rels.add("table", format!("../tables/table{table_no}.xml"), false);
                p.table_rels.push(rid);
                parts.push(NewPart::whole(format!("xl/tables/table{table_no}.xml"), table_xml(t, table_no, &table_dxfs[table_no - 1])));
                overrides.push((
                    format!("/xl/tables/table{table_no}.xml"),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
                ));
            }
            for l in &ws.links {
                let rid = l.is_external().then(|| p.rels.add("hyperlink", l.external_target().to_string(), true));
                p.link_rids.push(rid);
            }
            if !ws.notes.is_empty() {
                note_sheets += 1;
                p.legacy_rid = Some(p.rels.add("vmlDrawing", format!("../drawings/vmlDrawing{note_sheets}.vml"), false));
                p.rels.add("comments", format!("../comments{note_sheets}.xml"), false);
                parts.push(NewPart::whole(format!("xl/comments{note_sheets}.xml"), features::comments_xml(&ws.notes)));
                parts.push(NewPart::whole(format!("xl/drawings/vmlDrawing{note_sheets}.vml"), features::vml_xml(&ws.notes, next_block)));
                next_block += features::vml_blocks(&ws.notes);
                overrides.push((
                    format!("/xl/comments{note_sheets}.xml"),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
                ));
            }
            if !ws.drawings.is_empty() {
                drawing_no += 1;
                let built = drawing::build(&ws.drawings, &mut media, &mut chart_no);
                p.drawing_rel = Some(p.rels.add("drawing", format!("../drawings/drawing{drawing_no}.xml"), false));
                parts.push(NewPart::whole(format!("xl/drawings/drawing{drawing_no}.xml"), built.drawing));
                parts.push(NewPart::whole(format!("xl/drawings/_rels/drawing{drawing_no}.xml.rels"), built.rels));
                overrides
                    .push((format!("/xl/drawings/drawing{drawing_no}.xml"), "application/vnd.openxmlformats-officedocument.drawing+xml"));
                for c in built.charts {
                    overrides.push((format!("/{}", c.name), "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"));
                    parts.push(c);
                }
            }
            if !p.rels.is_empty() {
                parts.push(NewPart::whole(format!("xl/worksheets/_rels/sheet{}.xml.rels", i + 1), rels_xml(&p.rels.inner_xml())));
            }
            // Rows render on every core, a chunk of cells each, cut at row boundaries; each chunk is
            // compressed as soon as it is rendered, so the sheet's XML is never all in memory at once.
            let mut bounds = vec![0usize];
            let mut at = CELLS_PER_CHUNK;
            while at < p.cells.len() {
                let row = p.cells[at].row;
                while at < p.cells.len() && p.cells[at].row == row {
                    at += 1;
                }
                if at < p.cells.len() {
                    bounds.push(at);
                }
                at += CELLS_PER_CHUNK;
            }
            bounds.push(p.cells.len());
            let p_ref: &Prepared = p;
            let level = self.level;
            let last = bounds.len() - 2;
            let chunks = par_map(bounds.len() - 1, |k| {
                // The empty rows that belong between this chunk's first row and the next chunk's.
                let from = if k == 0 || p_ref.cells.is_empty() { 0 } else { p_ref.cells[bounds[k]].row };
                let to = if k == last { u32::MAX } else { p_ref.cells[bounds[k + 1]].row };
                let empty = &p_ref.empty_rows;
                let (a, b) = (empty.partition_point(|&r| r < from), empty.partition_point(|&r| r < to));
                let xml = render_rows(p_ref, &ws.results, &ws.rows, bounds[k]..bounds[k + 1], &empty[a..b]);
                Chunk::Deflated(deflate_piece(&xml, level))
            });
            let mut all = vec![Chunk::Raw(render_head(ws, p, i == self.active))];
            all.extend(chunks);
            all.push(Chunk::Raw(render_tail(ws, p)));
            parts.push(NewPart { name: format!("xl/worksheets/sheet{}.xml", i + 1), chunks: all });
            overrides.push((
                format!("/xl/worksheets/sheet{}.xml", i + 1),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
            ));
        }

        // Workbook part.
        let mut wb = String::from(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\" rupBuild=\"27328\"/><workbookPr defaultThemeVersion=\"166925\"/>",
        );
        wb.push_str(&format!("<bookViews><workbookView xWindow=\"240\" yWindow=\"15\" windowWidth=\"16095\" windowHeight=\"9660\" activeTab=\"{}\"/></bookViews><sheets>", self.active));
        for (i, ws) in self.sheets.iter().enumerate() {
            let state = if ws.hidden { " state=\"hidden\"" } else { "" };
            wb.push_str(&format!(
                "<sheet name=\"{}\" sheetId=\"{}\"{state} r:id=\"rId{}\"/>",
                crate::escape::escape_attr(&ws.name),
                i + 1,
                i + 1
            ));
        }
        wb.push_str("</sheets>");
        let any_filter = self.sheets.iter().any(|ws| ws.filter.is_some());
        if !self.names.is_empty() || any_filter {
            let mut names: Vec<(String, String, Option<usize>, bool)> =
                self.names.iter().map(|(n, f, s)| (n.clone(), f.clone(), *s, false)).collect();
            // Excel keeps a hidden name for each sheet's filter range.
            for (i, ws) in self.sheets.iter().enumerate() {
                if let Some(area) = &ws.filter {
                    names.push(("_xlnm._FilterDatabase".into(), features::filter_reference(&ws.name, area), Some(i), true));
                }
            }
            names.sort_by(|a, b| a.0.to_lowercase().cmp(&b.0.to_lowercase()).then(a.2.cmp(&b.2)));
            wb.push_str("<definedNames>");
            for (name, formula, sheet, hidden) in &names {
                let local = sheet.map(|s| format!(" localSheetId=\"{s}\"")).unwrap_or_default();
                let hide = if *hidden { " hidden=\"1\"" } else { "" };
                wb.push_str(&format!(
                    "<definedName name=\"{}\"{local}{hide}>{}</definedName>",
                    crate::escape::escape_attr(name),
                    escape(formula)
                ));
            }
            wb.push_str("</definedNames>");
        }
        wb.push_str("<calcPr calcId=\"191029\" fullCalcOnLoad=\"1\"/></workbook>");

        let n = self.sheets.len();
        let mut wb_rels = String::new();
        for i in 0..n {
            wb_rels.push_str(&format!(
                "<Relationship Id=\"rId{}\" Type=\"{REL}/worksheet\" Target=\"worksheets/sheet{}.xml\"/>",
                i + 1,
                i + 1
            ));
        }
        wb_rels.push_str(&format!("<Relationship Id=\"rId{}\" Type=\"{REL}/theme\" Target=\"theme/theme1.xml\"/>", n + 1));
        wb_rels.push_str(&format!("<Relationship Id=\"rId{}\" Type=\"{REL}/styles\" Target=\"styles.xml\"/>", n + 2));
        let mut next = n + 3;
        if !sst.is_empty() {
            wb_rels.push_str(&format!("<Relationship Id=\"rId{next}\" Type=\"{REL}/sharedStrings\" Target=\"sharedStrings.xml\"/>"));
            next += 1;
        }
        if any_dynamic {
            wb_rels.push_str(&format!("<Relationship Id=\"rId{next}\" Type=\"{REL}/sheetMetadata\" Target=\"metadata.xml\"/>"));
        }

        let mut sst_xml: Vec<u8> = Vec::new();
        if !sst.is_empty() {
            // Sized up front (16 bytes of tags per item), so a big table isn't copied as it grows.
            let size: usize = sst
                .iter()
                .map(|item| match item {
                    SstItem::Plain(s) => s.len() + 16,
                    SstItem::Rich(runs) => runs.iter().map(|(text, _)| text.len() + 128).sum(),
                })
                .sum();
            sst_xml.reserve(size + 256);
            sst_xml.extend_from_slice(format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"{}\" uniqueCount=\"{}\">", sst.len(), sst.len()).as_bytes());
            for item in &sst {
                match item {
                    SstItem::Plain(s) => {
                        let pad = s.starts_with(char::is_whitespace) || s.ends_with(char::is_whitespace);
                        sst_xml.extend_from_slice(if pad { b"<si><t xml:space=\"preserve\">" } else { b"<si><t>" });
                        escape_into(&mut sst_xml, s);
                        sst_xml.extend_from_slice(b"</t></si>");
                    }
                    SstItem::Rich(runs) => features::rich_si_into(&mut sst_xml, runs),
                }
            }
            sst_xml.extend_from_slice(b"</sst>");
        }

        let mut ct = String::from(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>",
        );
        if note_sheets > 0 {
            ct.push_str("<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>");
        }
        for (ext, kind) in &media.extensions {
            ct.push_str(&format!("<Default Extension=\"{ext}\" ContentType=\"{kind}\"/>"));
        }
        let mut all_overrides: Vec<(String, &str)> = vec![
            ("/docProps/app.xml".into(), "application/vnd.openxmlformats-officedocument.extended-properties+xml"),
            ("/docProps/core.xml".into(), "application/vnd.openxmlformats-package.core-properties+xml"),
            ("/xl/workbook.xml".into(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"),
            ("/xl/styles.xml".into(), "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"),
            ("/xl/theme/theme1.xml".into(), "application/vnd.openxmlformats-officedocument.theme+xml"),
        ];
        all_overrides.extend(overrides);
        if !sst.is_empty() {
            all_overrides
                .push(("/xl/sharedStrings.xml".into(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"));
        }
        if any_dynamic {
            all_overrides
                .push(("/xl/metadata.xml".into(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"));
        }
        for (part, kind) in &all_overrides {
            ct.push_str(&format!("<Override PartName=\"{part}\" ContentType=\"{kind}\"/>"));
        }
        ct.push_str("</Types>");

        let now = w3c(self.made_at.unwrap_or_else(crate::zip::unix_now));
        let core = format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">{}<dc:creator>{}</dc:creator><cp:lastModifiedBy>{}</cp:lastModifiedBy><dcterms:created xsi:type=\"dcterms:W3CDTF\">{now}</dcterms:created><dcterms:modified xsi:type=\"dcterms:W3CDTF\">{now}</dcterms:modified></cp:coreProperties>",
            self.title.as_ref().map(|t| format!("<dc:title>{}</dc:title>", escape(t))).unwrap_or_default(),
            escape(self.author.as_deref().unwrap_or("")),
            escape(self.author.as_deref().unwrap_or("")),
        );
        let app = format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>{}<LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion></Properties>",
            self.company.as_ref().map(|c| format!("<Company>{}</Company>", escape(c))).unwrap_or_default()
        );
        let root_rels = rels_xml(&format!(
            "<Relationship Id=\"rId1\" Type=\"{REL}/officeDocument\" Target=\"xl/workbook.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/><Relationship Id=\"rId3\" Type=\"{REL}/extended-properties\" Target=\"docProps/app.xml\"/>"
        ));

        let mut items: Vec<Item<'_>> = vec![
            Item::New(NewPart::whole("[Content_Types].xml", ct.into_bytes())),
            Item::New(NewPart::whole("_rels/.rels", root_rels)),
            Item::New(NewPart::whole("docProps/app.xml", app.into_bytes())),
            Item::New(NewPart::whole("docProps/core.xml", core.into_bytes())),
            Item::New(NewPart::whole("xl/workbook.xml", wb.into_bytes())),
            Item::New(NewPart::whole("xl/_rels/workbook.xml.rels", rels_xml(&wb_rels))),
            Item::New(NewPart::whole("xl/styles.xml", self.styles.xml(&dxfs))),
            Item::New(NewPart::whole("xl/theme/theme1.xml", THEME.as_bytes().to_vec())),
        ];
        if !sst.is_empty() {
            items.push(Item::New(NewPart::whole("xl/sharedStrings.xml", sst_xml)));
        }
        if any_dynamic {
            items.push(Item::New(NewPart::whole("xl/metadata.xml", METADATA.as_bytes().to_vec())));
        }
        items.extend(parts.into_iter().map(Item::New));
        items.extend(media.parts().map(Item::New));
        write_package(items, self.level, self.made_at)
    }
}

/// One entry of the shared string table.
enum SstItem<'a> {
    Plain(&'a str),
    Rich(&'a [features::Run]),
}

fn rels_xml(inner: &str) -> Vec<u8> {
    format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{inner}</Relationships>").into_bytes()
}

pub(crate) fn table_xml(t: &Table, id: usize, dxfs: &[Option<u32>]) -> Vec<u8> {
    let area = t.area.name();
    let mut x = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"{id}\" name=\"{n}\" displayName=\"{n}\" ref=\"{area}\" totalsRowShown=\"0\">",
        n = escape(&t.name)
    );
    if t.autofilter {
        x.push_str(&format!("<autoFilter ref=\"{area}\"/>"));
    }
    x.push_str(&format!("<tableColumns count=\"{}\">", t.columns.len()));
    for (i, c) in t.columns.iter().enumerate() {
        x.push_str(&format!("<tableColumn id=\"{}\" name=\"{}\"", i + 1, escape(&table_header_name(&c.header))));
        if let Some(Some(d)) = dxfs.get(i) {
            x.push_str(&format!(" dataDxfId=\"{d}\""));
        }
        match &c.formula {
            Some(f) => {
                let stored = crate::formula::to_file(f, Some(&t.name)).text;
                x.push_str(&format!("><calculatedColumnFormula>{}</calculatedColumnFormula></tableColumn>", escape(&stored)));
            }
            None => x.push_str("/>"),
        }
    }
    x.push_str(&format!(
        "</tableColumns><tableStyleInfo name=\"{}\" showFirstColumn=\"0\" showLastColumn=\"0\" showRowStripes=\"{}\" showColumnStripes=\"0\"/></table>",
        escape(&t.style),
        u8::from(t.banded_rows)
    ));
    x.into_bytes()
}

/// Table column names are stored as shown, except that every control character (a line break, a tab,
/// a carriage return) is written `_xHHHH_`, as is a literal `_xHHHH_`.
fn table_header_name(header: &str) -> String {
    crate::escape::escape_strict(header)
}

fn w3c(secs: u64) -> String {
    let (y, m, d) = crate::date::civil_from_days((secs / 86_400) as i64);
    let rem = secs % 86_400;
    format!("{y:04}-{m:02}-{d:02}T{:02}:{:02}:{:02}Z", rem / 3600, rem % 3600 / 60, rem % 60)
}
