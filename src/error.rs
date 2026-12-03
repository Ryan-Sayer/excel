use std::fmt;

/// Everything that can go wrong reading, writing or editing a workbook.
///
/// It implements [`std::error::Error`] and `Display` (the text is written to be shown to a person), so
/// it works with `?`, `Box<dyn Error>` and `anyhow`. It is `#[non_exhaustive]`: new kinds may be
/// added, so keep a `_` arm when you `match` on it.
///
/// An error *in a cell* (`#N/A`, `#DIV/0!`) is not one of these: it is a
/// [`Value::Error`](crate::Value::Error). The [guide](crate::guide::errors) says when each variant
/// happens and what to do about it.
///
/// ```
/// use excel::{Error, Workbook};
///
/// match Workbook::from_bytes(b"Name,Amount\n".to_vec()) {
///     Err(Error::Unsupported(why)) => println!("cannot read that: {why}"),
///     Err(other) => println!("failed: {other}"),
///     Ok(_) => println!("opened"),
/// }
/// ```
#[derive(Debug, thiserror::Error)]
#[non_exhaustive]
pub enum Error {
    /// A file could not be read or written: it is missing, locked or unreadable, or the disk is full.
    /// Also a reader passed to [`Workbook::from_reader`](crate::Workbook::from_reader) that fails.
    /// Look at [`std::io::Error::kind`] for the cause.
    #[error(transparent)]
    Io(#[from] std::io::Error),
    /// The bytes are not a ZIP package, or the package is damaged: cut short, a bad directory, or a
    /// compression method other than stored or deflate. An `.xlsx` that was cut off in a download
    /// gives this.
    #[error("not a readable .xlsx package: {0}")]
    Zip(String),
    /// A part the workbook needs is missing from the package, such as `xl/workbook.xml`. A zip that
    /// is not an Excel workbook (an OpenDocument `.ods`, say) gives this.
    #[error("the workbook has no {0}")]
    MissingPart(String),
    /// A part's XML could not be understood: a sheet that points at no part, a row that could not be
    /// read. The file is damaged or was written by a program that breaks the format.
    #[error("{part}: {message}")]
    Xml {
        /// The package part, such as `xl/workbook.xml`.
        part: String,
        /// What was wrong.
        message: String,
    },
    /// No sheet has that name. Reading matches names ignoring case; [`Editor::set_cell`](crate::Editor::set_cell)
    /// needs an exact match.
    #[error("no sheet is called {0:?}")]
    NoSuchSheet(String),
    /// No table has that name (names are matched ignoring case).
    #[error("no table is called {0:?}")]
    NoSuchTable(String),
    /// A table has no column with that heading (headings are matched ignoring case). Given by
    /// [`Editor::append`](crate::Editor::append).
    #[error("table {table:?} has no column {column:?}")]
    NoSuchColumn {
        /// The table.
        table: String,
        /// The heading asked for.
        column: String,
    },
    /// The request cannot be done safely, or is not supported. The text says why. Examples: reading
    /// the cells of a chart sheet, a sheet too sparse to hold as a grid, a file that is plain text, an
    /// `.xls` that cannot be edited, appending under a table's totals row or over existing cells,
    /// writing a [`write::Workbook`](crate::write::Workbook) twice.
    #[error("{0}")]
    Unsupported(String),
    /// A value breaks one of Excel's rules: a sheet or table name, text that is too long, a number
    /// that is not finite, a cell past Excel's last, a bad range, overlapping merges. The text names the
    /// rule; the [limits chapter](crate::guide::limits) lists them. Also given for text that is not a
    /// cell address ([`cell::parse_cell`](crate::cell::parse_cell)).
    #[error("{0}")]
    Invalid(String),
    /// The workbook is password protected and no password was given (Excel's own default password,
    /// which opens "read-only recommended" files, didn't work either). Open it with
    /// [`Workbook::open_with_password`](crate::Workbook::open_with_password) (the `encryption`
    /// feature). See [Password-protected workbooks](crate::guide::passwords).
    #[error("the workbook is password protected")]
    Encrypted,
    /// The password given doesn't open the workbook.
    #[error("the password is wrong")]
    WrongPassword,
    /// A row couldn't be turned into the type asked for (the `serde` feature). The message names the
    /// column and the problem, such as `column "Qty": 2.5 is not a whole number`.
    #[error("row {row}: {message}")]
    Deserialize {
        /// The row number as Excel shows it (1 is the first row).
        row: u32,
        /// What was wrong, naming the column.
        message: String,
    },
}

/// Shorthand for results in this crate: `Result<T>` is `Result<T, excel::Error>`.
pub type Result<T, E = Error> = std::result::Result<T, E>;

pub(crate) fn xml_error(part: &str, message: impl fmt::Display) -> Error {
    Error::Xml { part: part.to_string(), message: message.to_string() }
}
