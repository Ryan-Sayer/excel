use std::fmt;

/// Everything that can go wrong reading, writing or editing a workbook.
#[derive(Debug, thiserror::Error)]
#[non_exhaustive]
pub enum Error {
    /// The file could not be read or written.
    #[error(transparent)]
    Io(#[from] std::io::Error),
    /// The file is not a ZIP package, or the package is damaged.
    #[error("not a readable .xlsx package: {0}")]
    Zip(String),
    /// A part the workbook needs is missing from the package.
    #[error("the workbook has no {0}")]
    MissingPart(String),
    /// A part's XML could not be understood.
    #[error("{part}: {message}")]
    Xml {
        /// The package part, such as `xl/workbook.xml`.
        part: String,
        /// What was wrong.
        message: String,
    },
    /// No sheet has that name.
    #[error("no sheet is called {0:?}")]
    NoSuchSheet(String),
    /// No table has that name.
    #[error("no table is called {0:?}")]
    NoSuchTable(String),
    /// A table has no column with that heading.
    #[error("table {table:?} has no column {column:?}")]
    NoSuchColumn {
        /// The table.
        table: String,
        /// The heading asked for.
        column: String,
    },
    /// The request cannot be done safely on this workbook.
    #[error("{0}")]
    Unsupported(String),
    /// A value given to the writer breaks one of Excel's rules (sheet names, cell limits and so on).
    #[error("{0}")]
    Invalid(String),
    /// The workbook is password protected and no password was given (Excel's own default password,
    /// which opens "read-only recommended" files, did not work either). Open it with
    /// [`Workbook::open_with_password`](crate::Workbook) (the `encryption` feature).
    #[error("the workbook is password protected")]
    Encrypted,
    /// The password given does not open the workbook.
    #[error("the password is wrong")]
    WrongPassword,
    /// A row couldn't be turned into the type asked for (the `serde` feature).
    #[error("row {row}: {message}")]
    Deserialize {
        /// The row number as Excel shows it (1 is the first row).
        row: u32,
        /// What was wrong, naming the column.
        message: String,
    },
}

/// Shorthand for results in this crate.
pub type Result<T, E = Error> = std::result::Result<T, E>;

pub(crate) fn xml_error(part: &str, message: impl fmt::Display) -> Error {
    Error::Xml { part: part.to_string(), message: message.to_string() }
}
