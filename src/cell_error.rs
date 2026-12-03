//! The errors a cell can hold, such as `#N/A`.
//!
//! These are values in a spreadsheet, not Rust errors: a formula that divides by zero shows
//! `#DIV/0!`, and the cell holds [`CellError::Div0`]. A reader gets one as
//! [`Value::Error`](crate::Value::Error); a writer writes one with
//! [`CellValue::Error`](crate::write::CellValue::Error).

use std::fmt;
use std::str::FromStr;

/// An error value in a cell, such as `#N/A` or `#DIV/0!`.
///
/// ```
/// use excel::CellError;
///
/// assert_eq!(CellError::NotAvailable.as_str(), "#N/A");
/// assert_eq!("#DIV/0!".parse(), Ok(CellError::Div0));
/// ```
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[repr(u8)]
pub enum CellError {
    /// `#NULL!`: two ranges that don't meet.
    Null,
    /// `#DIV/0!`: division by zero.
    Div0,
    /// `#VALUE!`: the wrong kind of value. Errors this crate doesn't recognise read as this too.
    Value,
    /// `#REF!`: a reference to a cell that no longer exists.
    Ref,
    /// `#NAME?`: a name or function Excel doesn't know.
    Name,
    /// `#NUM!`: a number that's out of range.
    Num,
    /// `#N/A`: no value available, as from a lookup that found nothing.
    NotAvailable,
    /// `#GETTING_DATA`: still calculating or fetching.
    GettingData,
    /// `#SPILL!`: a dynamic array has no room to spill.
    Spill,
    /// `#CALC!`: a calculation Excel can't do, such as an empty array.
    Calc,
    /// `#FIELD!`: a missing field in a linked data type.
    Field,
    /// `#BLOCKED!`: a feature the workbook needs is turned off.
    Blocked,
    /// `#CONNECT!`: an external service couldn't be reached.
    Connect,
    /// `#BUSY!`: an external service is still working.
    Busy,
    /// `#UNKNOWN!`: a data type this version of Excel doesn't support.
    Unknown,
    /// `#EXTERNAL!`: an external data source returned an error.
    External,
    /// `#PYTHON!`: a Python in Excel formula failed.
    Python,
}

impl CellError {
    /// Every error, in the order of their `u8` codes (`CellError::Null as u8` is 0). Use it to loop
    /// over all of them.
    pub const ALL: [CellError; 17] = [
        CellError::Null,
        CellError::Div0,
        CellError::Value,
        CellError::Ref,
        CellError::Name,
        CellError::Num,
        CellError::NotAvailable,
        CellError::GettingData,
        CellError::Spill,
        CellError::Calc,
        CellError::Field,
        CellError::Blocked,
        CellError::Connect,
        CellError::Busy,
        CellError::Unknown,
        CellError::External,
        CellError::Python,
    ];

    /// The error as Excel shows it, such as `#N/A`. This is also what `Display` prints.
    pub const fn as_str(self) -> &'static str {
        match self {
            CellError::Null => "#NULL!",
            CellError::Div0 => "#DIV/0!",
            CellError::Value => "#VALUE!",
            CellError::Ref => "#REF!",
            CellError::Name => "#NAME?",
            CellError::Num => "#NUM!",
            CellError::NotAvailable => "#N/A",
            CellError::GettingData => "#GETTING_DATA",
            CellError::Spill => "#SPILL!",
            CellError::Calc => "#CALC!",
            CellError::Field => "#FIELD!",
            CellError::Blocked => "#BLOCKED!",
            CellError::Connect => "#CONNECT!",
            CellError::Busy => "#BUSY!",
            CellError::Unknown => "#UNKNOWN!",
            CellError::External => "#EXTERNAL!",
            CellError::Python => "#PYTHON!",
        }
    }

    /// The error spelled `text` exactly as Excel writes it (`#N/A`, `#DIV/0!`...), or `None` if it
    /// isn't one. Case counts and spaces are not trimmed.
    ///
    /// ```
    /// use excel::CellError;
    /// assert_eq!(CellError::parse("#REF!"), Some(CellError::Ref));
    /// assert_eq!(CellError::parse("#ref!"), None);
    /// ```
    pub fn parse(text: &str) -> Option<CellError> {
        CellError::ALL.into_iter().find(|e| e.as_str() == text)
    }

    /// The error a file spelled `text`: unknown spellings read as `#VALUE!`.
    pub(crate) fn from_file(text: &str) -> CellError {
        CellError::parse(text.trim()).unwrap_or(CellError::Value)
    }
}

impl fmt::Display for CellError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(self.as_str())
    }
}

/// The text isn't an error Excel writes.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ParseCellErrorError;

impl fmt::Display for ParseCellErrorError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str("not an Excel error value")
    }
}

impl std::error::Error for ParseCellErrorError {}

impl FromStr for CellError {
    type Err = ParseCellErrorError;

    fn from_str(text: &str) -> Result<Self, Self::Err> {
        CellError::parse(text).ok_or(ParseCellErrorError)
    }
}

#[cfg(test)]
mod tests {
    use super::CellError;

    #[test]
    fn all_is_in_code_order_and_round_trips() {
        for (i, e) in CellError::ALL.into_iter().enumerate() {
            assert_eq!(e as usize, i);
            assert_eq!(CellError::parse(e.as_str()), Some(e));
        }
        assert_eq!(CellError::from_file("#WHAT?"), CellError::Value);
        assert_eq!(CellError::from_file(" #N/A "), CellError::NotAvailable);
    }
}
