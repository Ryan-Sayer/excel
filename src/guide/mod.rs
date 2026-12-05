//! A guide to the `excel` crate, one chapter for each thing you do with it.
//!
//! Every example in these chapters is compiled and run when the crate's documentation tests run, so
//! they show what the code really does. Most build their own workbook in memory and read it back, so
//! you can paste them into a `main` and watch them work.
//!
//! | Chapter | What it covers |
//! | --- | --- |
//! | [`getting_started`] | Install, feature flags, the three main types and when to use which |
//! | [`reading`] | Opening, sheets, `range` and `rows`, values, dates, formulas, tables, names, merged cells |
//! | [`serde`] | Rows into your own structs |
//! | [`chrono_dates`] | Dates as `chrono` types |
//! | [`writing`] | New workbooks: formats, tables, formulas, validation, charts and the rest |
//! | [`editing`] | Changing a workbook in place without losing anything |
//! | [`csv`] | CSV and TSV: reading with type inference, encodings and delimiters; writing for Excel |
//! | [`old_and_odd_files`] | `.xls`, XML Spreadsheet 2003, text with an Excel name, what is not supported |
//! | [`passwords`] | Password-protected workbooks |
//! | [`errors`] | Every [`Error`](crate::Error) and what to do about it |
//! | [`limits`] | Excel's rules and which of them the crate enforces |
//! | [`performance`] | How reading and writing work, and how to choose between `rows` and `range` |
//! | [`testing`] | How the crate is tested |

/// Install, feature flags, the three main types and when to use which.
pub mod getting_started {
    #![doc = include_str!("getting_started.md")]
}

/// Opening workbooks and reading sheets, values, dates, formulas, tables and names.
pub mod reading {
    #![doc = include_str!("reading.md")]
}

/// Rows into your own structs with serde.
pub mod serde {
    #![doc = include_str!("serde.md")]
}

/// Dates as chrono types.
pub mod chrono_dates {
    #![doc = include_str!("chrono_dates.md")]
}

/// Writing new workbooks.
pub mod writing {
    #![doc = include_str!("writing.md")]
}

/// Editing an existing workbook in place.
pub mod editing {
    #![doc = include_str!("editing.md")]
}

/// Reading and writing CSV and tab-separated text.
pub mod csv {
    #![doc = include_str!("csv.md")]
}

/// `.xls`, XML Spreadsheet 2003, text files with Excel names, and what is not supported.
pub mod old_and_odd_files {
    #![doc = include_str!("old_and_odd_files.md")]
}

/// Password-protected workbooks.
pub mod passwords {
    #![doc = include_str!("passwords.md")]
}

/// Every error, when it happens, and what to do.
pub mod errors {
    #![doc = include_str!("errors.md")]
}

/// Excel's rules and the limits the crate enforces.
pub mod limits {
    #![doc = include_str!("limits.md")]
}

/// How reading and writing work, and how to choose.
pub mod performance {
    #![doc = include_str!("performance.md")]
}

/// How the crate is tested.
pub mod testing {
    #![doc = include_str!("testing.md")]
}
