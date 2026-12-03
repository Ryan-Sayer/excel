//! Pure-Rust Excel workbooks.
//!
//! - [`Workbook`] reads `.xlsx`/`.xlsm`: values, dates, formulas, tables and defined names, streaming
//!   rows so a huge sheet never sits in memory whole. It reads Excel 97–2003 `.xls` (BIFF8) values
//!   too, through the same rows and ranges.
//! - [`write::Workbook`] writes new workbooks: styles, tables with calculated columns, dynamic-array
//!   formulas, conditional formats, data validation. Formulas are written the way Excel shows them;
//!   the `_xlfn.` spellings the file format needs are added for you.
//! - [`Editor`] changes an existing workbook in place (append rows to a table, set cells) and keeps
//!   every other part of the file byte for byte, so nothing Excel put there is lost.

pub mod cell;
mod cell_error;
#[cfg(feature = "encryption")]
mod crypto;
pub mod date;
#[cfg(feature = "serde")]
pub mod de;
mod edit;
mod error;
mod escape;
pub mod formula;
mod package;
mod read;
pub mod write;
mod xls;
mod xml;
mod zip;

pub use cell::Area;
pub use cell_error::{CellError, ParseCellErrorError};
#[cfg(feature = "encryption")]
pub use crypto::decrypt;
pub use edit::{Editor, NewValue, TableAppend};
pub use error::{Error, Result};
pub use package::{DefinedName, SheetInfo, SheetKind, Visibility};
pub use read::{Cell, Range, Row, Rows, Table, TableColumn, Value, Workbook};

/// True when Excel has the file open on this computer or through OneDrive: Excel keeps a
/// `~$name.xlsx` lock file beside a workbook while it is open. Write only when this is false.
pub fn is_open_in_excel(path: impl AsRef<std::path::Path>) -> bool {
    let path = path.as_ref();
    let (Some(dir), Some(name)) = (path.parent(), path.file_name().and_then(|n| n.to_str())) else {
        return false;
    };
    // Excel drops the first two characters of long names for the lock file.
    let candidates = [format!("~${name}"), format!("~${}", name.chars().skip(2).collect::<String>())];
    candidates.iter().any(|c| dir.join(c).exists())
}
