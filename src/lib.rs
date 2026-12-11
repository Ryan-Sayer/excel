//! Read, write and edit Excel workbooks in pure Rust. No Office needed.
//!
//! This crate does three jobs with one set of types:
//!
//! - [`Workbook`] **reads** `.xlsx` and `.xlsm` files (and `.xlsb`, old `.xls`, "XML Spreadsheet
//!   2003" and OpenDocument `.ods` files, and CSV or tab-separated text): values, dates, formulas,
//!   tables, defined names and merged cells. [`Workbook::rows`]
//!   streams a sheet so a huge one never sits in memory whole; [`Workbook::range`] loads a sheet
//!   into a grid.
//! - [`write::Workbook`] **writes** new workbooks: formats, tables with calculated columns,
//!   formulas (including dynamic arrays), conditional formatting, data validation, hyperlinks,
//!   notes, pictures and charts.
//! - [`Editor`] **edits** an existing workbook in place: append rows to a table, set cells. It
//!   rewrites only the rows that change and copies every other byte of the file as it was, so
//!   nothing Excel put there is lost.
//!
//! # Read
//!
//! ```
//! use excel::Workbook;
//! # let bytes = {
//! #     let mut w = excel::write::Workbook::new();
//! #     let id = w.add_sheet("Data")?;
//! #     w.sheet(id).write(0, 0, "Item", None)?.write(0, 1, "Price", None)?;
//! #     w.sheet(id).write(1, 0, "Pen", None)?.write(1, 1, 12.5, None)?;
//! #     w.to_bytes()?
//! # };
//!
//! let book = Workbook::from_bytes(bytes)?; // or Workbook::open("book.xlsx")?
//! let range = book.range("Data")?;
//! assert_eq!(range.get(1, 0).as_str(), Some("Pen"));
//! assert_eq!(range.get(1, 1).as_f64(), Some(12.5));
//! # Ok::<(), excel::Error>(())
//! ```
//!
//! # Write
//!
//! ```
//! use excel::write::{Format, Workbook};
//!
//! let mut book = Workbook::new();
//! let money = book.add_format(Format::new().num_format("#,##0.00"));
//! let id = book.add_sheet("Sales")?;
//! let sheet = book.sheet(id);
//! sheet.write(0, 0, "Amount", None)?;
//! sheet.write(1, 0, 710.49, Some(money))?;
//! sheet.formula(2, 0, "=SUM(A2:A2)", Some(money), 710.49)?;
//! let bytes = book.to_bytes()?; // or book.save("sales.xlsx")?
//! # assert!(bytes.starts_with(b"PK"));
//! # Ok::<(), excel::Error>(())
//! ```
//!
//! # Edit
//!
//! ```
//! use excel::{Area, Editor, TableAppend, Workbook};
//! use excel::write::{Table, TableColumn, Workbook as Writer};
//! # let bytes = {
//! #     let mut w = Writer::new();
//! #     let id = w.add_sheet("Data")?;
//! #     let sheet = w.sheet(id);
//! #     sheet.add_table(Table::new("Sales", Area::new(0, 0, 1, 1), vec![TableColumn::new("Item"), TableColumn::new("Price")]))?;
//! #     sheet.write(1, 0, "Pen", None)?.write(1, 1, 12.5, None)?;
//! #     w.to_bytes()?
//! # };
//!
//! let mut editor = Editor::from_bytes(bytes)?; // or Editor::open("book.xlsx")?
//! editor.append("Sales", TableAppend::new().set("Item", "Ruler").set("Price", 8.0))?;
//! let edited = editor.to_bytes()?; // or editor.save("book.xlsx")?
//!
//! let book = Workbook::from_bytes(edited)?;
//! assert_eq!(book.table("Sales")?.area, Area::new(0, 0, 2, 1));
//! # Ok::<(), excel::Error>(())
//! ```
//!
//! # The guide
//!
//! The [`guide`] module is a short book with a chapter for each job, and chapters on old and odd
//! files, errors, limits, speed and memory, and how the crate is tested:
//!
//! - [Getting started](guide::getting_started)
//! - [Reading](guide::reading), [rows into structs with serde](guide::serde), [chrono dates](guide::chrono_dates)
//! - [Writing](guide::writing)
//! - [Editing](guide::editing)
//! - [CSV and TSV](guide::csv)
//! - [Old and odd files](guide::old_and_odd_files)
//! - [Password-protected workbooks](guide::passwords)
//! - [Errors](guide::errors)
//! - [Limits and Excel's rules](guide::limits)
//! - [Performance and memory](guide::performance)
//! - [Testing and robustness](guide::testing)
//!
//! # Feature flags
//!
//! `encryption` is on by default; `serde` and `chrono` are off.
//!
//! | Feature | Adds |
//! | --- | --- |
//! | `encryption` (default) | Password-protected workbooks: `Workbook::open_with_password`, `Editor::open_with_password`, `decrypt`, and writing them with `save_with_password` and `encrypt`; see [the guide](guide::passwords). |
//! | `serde` | [`Range::deserialize`] and [`Row::deserialize`] turn rows into your own types; see the [`de`] module. |
//! | `chrono` | [`Value::as_datetime`], [`Value::as_date`], [`Value::as_time`], [`Value::as_duration`], and [`date::to_chrono`]. |
//!
//! # Where things are
//!
//! | You want to | Use |
//! | --- | --- |
//! | read a workbook | [`Workbook`], then [`Workbook::rows`], [`Workbook::range`] or [`Workbook::range_in`] |
//! | write a new workbook | [`write::Workbook`], [`write::Worksheet`], [`write::Format`] |
//! | change an existing workbook | [`Editor`] |
//! | work with addresses like `B3:D9` | [`Area`], [`cell`] |
//! | read or write CSV and TSV | [`Workbook::from_csv`], [`Range::to_csv`], [`CsvOptions`], [`CsvWriteOptions`] |
//! | convert dates | [`date`] |
//! | convert formulas between what you type and what the file stores | [`formula`] |
//! | match on an error value such as `#N/A` | [`CellError`] |
//! | check whether Excel has a file open | [`is_open_in_excel`] |

#![cfg_attr(docsrs, feature(doc_cfg))]
#![warn(rustdoc::broken_intra_doc_links)]

pub mod cell;
mod cell_error;
mod cfbwrite;
#[cfg(feature = "encryption")]
mod crypto;
mod csv;
pub mod date;
#[cfg(feature = "serde")]
pub mod de;
mod edit;
mod error;
mod escape;
mod file_format;
pub mod formula;
pub mod guide;
mod ods;
mod package;
mod read;
pub mod write;
mod xls;
mod xlsb;
mod xml;
mod zip;

pub use cell::Area;
pub use cell_error::{CellError, ParseCellErrorError};
#[cfg(feature = "encryption")]
pub use crypto::{decrypt, encrypt};
pub use csv::{CsvEncoding, CsvOptions, CsvQuoting, CsvWriteOptions, DateFormat, LineEnding};
pub use edit::{Editor, NewTable, NewValue, TableAppend};
pub use error::{Error, Result};
pub use file_format::FileFormat;
pub use package::{DefinedName, SheetInfo, SheetKind, Visibility};
pub use read::{Cell, Range, Row, Rows, Table, TableColumn, Validation, Value, Workbook};

/// True when Excel has the file open on this computer or through OneDrive.
///
/// Excel keeps a `~$name.xlsx` lock file beside a workbook while it is open, and this looks for
/// it. Check it before you write over a file someone may be working in. It only looks for the lock
/// file, so a lock file left behind by a crash counts as open.
///
/// For a file that does not exist, or a path with no file name, the answer is `false`.
///
/// ```
/// // Nothing has this file open.
/// assert!(!excel::is_open_in_excel("no-such-folder/report.xlsx"));
/// ```
///
/// A typical use, before saving an edit:
///
/// ```no_run
/// let path = "report.xlsx";
/// if excel::is_open_in_excel(path) {
///     eprintln!("{path} is open in Excel; close it and try again");
/// } else {
///     let editor = excel::Editor::open(path)?;
///     editor.save(path)?;
/// }
/// # Ok::<(), excel::Error>(())
/// ```
pub fn is_open_in_excel(path: impl AsRef<std::path::Path>) -> bool {
    let path = path.as_ref();
    let (Some(dir), Some(name)) = (path.parent(), path.file_name().and_then(|n| n.to_str())) else {
        return false;
    };
    // Excel drops the first two characters of long names for the lock file.
    let candidates = [format!("~${name}"), format!("~${}", name.chars().skip(2).collect::<String>())];
    candidates.iter().any(|c| dir.join(c).exists())
}
