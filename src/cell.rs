//! Cell addresses: `A1` and zero-based (row, column) pairs.
//!
//! Everywhere in this crate rows and columns count from **zero**: `(0, 0)` is `A1`, and `(1, 2)` is
//! `C2`. This module converts between that and the `A1` text Excel shows, and has [`Area`], a
//! rectangle of cells.
//!
//! ```
//! use excel::cell::{cell_name, col_name, parse_cell};
//!
//! assert_eq!(cell_name(0, 0), "A1");
//! assert_eq!(cell_name(9, 27), "AB10");
//! assert_eq!(col_name(16_383), "XFD"); // Excel's last column
//! assert_eq!(parse_cell("$C$3")?, (2, 2));
//! # Ok::<(), excel::Error>(())
//! ```

use crate::error::{Error, Result};

/// The last row Excel allows (zero-based).
pub const MAX_ROW: u32 = 1_048_575;
/// The last column Excel allows (zero-based, column XFD).
pub const MAX_COL: u16 = 16_383;

/// Column letters for a zero-based column: 0 is `A`, 27 is `AB`.
///
/// ```
/// assert_eq!(excel::cell::col_name(0), "A");
/// assert_eq!(excel::cell::col_name(26), "AA");
/// ```
pub fn col_name(col: u16) -> String {
    let mut buf = [0u8; 3];
    let n = col_letters(col, &mut buf);
    String::from_utf8_lossy(&buf[3 - n..]).into_owned()
}

/// Writes the letters right-aligned into `buf` and returns how many there are.
pub(crate) fn col_letters(col: u16, buf: &mut [u8; 3]) -> usize {
    let mut n = col as u32 + 1;
    let mut i = 3;
    while n > 0 {
        i -= 1;
        buf[i] = b'A' + ((n - 1) % 26) as u8;
        n = (n - 1) / 26;
    }
    3 - i
}

/// `A1`-style address of a zero-based cell.
///
/// ```
/// assert_eq!(excel::cell::cell_name(0, 0), "A1");
/// assert_eq!(excel::cell::cell_name(1_048_575, 16_383), "XFD1048576");
/// ```
pub fn cell_name(row: u32, col: u16) -> String {
    format!("{}{}", col_name(col), row + 1)
}

/// Appends `A1` for a zero-based cell without allocating.
pub(crate) fn push_cell_name(out: &mut Vec<u8>, row: u32, col: u16) {
    let mut buf = [0u8; 3];
    let n = col_letters(col, &mut buf);
    out.extend_from_slice(&buf[3 - n..]);
    push_u32(out, row + 1);
}

pub(crate) fn push_u32(out: &mut Vec<u8>, n: u32) {
    push_u64(out, n.into());
}

pub(crate) fn push_u64(out: &mut Vec<u8>, mut n: u64) {
    let mut buf = [0u8; 20];
    let mut i = buf.len();
    loop {
        i -= 1;
        buf[i] = b'0' + (n % 10) as u8;
        n /= 10;
        if n == 0 {
            break;
        }
    }
    out.extend_from_slice(&buf[i..]);
}

/// Reads an `A1` address (dollar signs allowed, any case) into a zero-based `(row, column)`.
///
/// # Errors
///
/// [`Error::Invalid`] when the text is not a cell address or is past Excel's last cell
/// ([`MAX_ROW`], [`MAX_COL`]).
///
/// ```
/// use excel::cell::parse_cell;
///
/// assert_eq!(parse_cell("B3")?, (2, 1));
/// assert_eq!(parse_cell("$w$52058")?, (52057, 22));
/// assert!(parse_cell("A0").is_err()); // rows start at 1 in A1 notation
/// assert!(parse_cell("XFE1").is_err()); // past column XFD
/// # Ok::<(), excel::Error>(())
/// ```
pub fn parse_cell(text: &str) -> Result<(u32, u16)> {
    parse_cell_bytes(text.as_bytes()).ok_or_else(|| Error::Invalid(format!("{text:?} is not a cell address")))
}

pub(crate) fn parse_cell_bytes(b: &[u8]) -> Option<(u32, u16)> {
    let mut i = 0;
    if b.first() == Some(&b'$') {
        i += 1;
    }
    let mut col: u32 = 0;
    let letters_start = i;
    while i < b.len() && b[i].is_ascii_alphabetic() {
        col = col * 26 + (b[i].to_ascii_uppercase() - b'A' + 1) as u32;
        i += 1;
        if i - letters_start > 3 {
            return None;
        }
    }
    if i == letters_start {
        return None;
    }
    if b.get(i) == Some(&b'$') {
        i += 1;
    }
    let digits = &b[i..];
    if digits.is_empty() || !digits.iter().all(u8::is_ascii_digit) || digits.len() > 7 {
        return None;
    }
    let row: u32 = std::str::from_utf8(digits).ok()?.parse().ok()?;
    if row == 0 || row - 1 > MAX_ROW || col - 1 > MAX_COL as u32 {
        return None;
    }
    Some((row - 1, (col - 1) as u16))
}

/// The column part of an `A1` address only (for cells written without a row, rare but legal).
pub(crate) fn parse_col_prefix(b: &[u8]) -> Option<u16> {
    let mut col: u32 = 0;
    let mut n = 0;
    for &c in b {
        if !c.is_ascii_alphabetic() {
            break;
        }
        col = col * 26 + (c.to_ascii_uppercase() - b'A' + 1) as u32;
        n += 1;
        if n > 3 {
            return None;
        }
    }
    (n > 0 && n <= 3 && col >= 1).then(|| (col - 1) as u16)
}

/// A rectangle of cells, zero-based, with both ends included.
///
/// `Area::new(0, 0, 2, 1)` is `A1:B3`: rows 0 to 2 and columns 0 to 1. It is used to ask for part
/// of a sheet ([`Workbook::range_in`](crate::Workbook::range_in)), to describe where a table or
/// merged area is, and to say where a writer feature goes.
///
/// An `Area` does not check itself: build it with the first row and column **not after** the last
/// ones. [`Area::parse`] puts the corners in order for you.
///
/// ```
/// use excel::Area;
///
/// let area = Area::new(1, 1, 9, 3);
/// assert_eq!(area.name(), "B2:D10");
/// assert_eq!(area, Area::parse("B2:D10")?);
/// assert_eq!((area.height(), area.width()), (9, 3));
/// assert!(area.contains(5, 2) && !area.contains(0, 0));
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Area {
    /// Top row.
    pub first_row: u32,
    /// Left column.
    pub first_col: u16,
    /// Bottom row.
    pub last_row: u32,
    /// Right column.
    pub last_col: u16,
}

impl Area {
    /// An area from its corners, all zero-based: the top-left cell is `(first_row, first_col)` and
    /// the bottom-right is `(last_row, last_col)`. Both are inside the area.
    pub fn new(first_row: u32, first_col: u16, last_row: u32, last_col: u16) -> Self {
        Area { first_row, first_col, last_row, last_col }
    }

    /// Reads `A1:W52058` (or a single cell, `B3`). Dollar signs are allowed and any case. The corners
    /// may come in either order (`D4:A1` is `A1:D4`).
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] when either end is not a cell address.
    ///
    /// ```
    /// use excel::Area;
    ///
    /// assert_eq!(Area::parse("$A$1:C3")?, Area::new(0, 0, 2, 2));
    /// assert_eq!(Area::parse("c3:a1")?, Area::new(0, 0, 2, 2));
    /// assert_eq!(Area::parse("B3")?, Area::new(2, 1, 2, 1)); // one cell
    /// assert!(Area::parse("A1:").is_err());
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn parse(text: &str) -> Result<Self> {
        let (a, b) = text.split_once(':').unwrap_or((text, text));
        let (r0, c0) = parse_cell(a)?;
        let (r1, c1) = parse_cell(b)?;
        Ok(Area::new(r0.min(r1), c0.min(c1), r0.max(r1), c0.max(c1)))
    }

    /// The area as `A1:W52058`, or `B3` for a single cell.
    pub fn name(&self) -> String {
        if self.first_row == self.last_row && self.first_col == self.last_col {
            cell_name(self.first_row, self.first_col)
        } else {
            format!("{}:{}", cell_name(self.first_row, self.first_col), cell_name(self.last_row, self.last_col))
        }
    }

    /// Whether the cell at `(row, col)` lies inside the area, edges included.
    pub fn contains(&self, row: u32, col: u16) -> bool {
        (self.first_row..=self.last_row).contains(&row) && (self.first_col..=self.last_col).contains(&col)
    }

    /// The number of rows the area covers. A back-to-front area counts as one row.
    pub fn height(&self) -> u32 {
        self.last_row.saturating_sub(self.first_row).saturating_add(1)
    }

    /// The number of columns the area covers. A back-to-front area counts as one column.
    pub fn width(&self) -> u16 {
        self.last_col.saturating_sub(self.first_col).saturating_add(1)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn names_and_parsing() {
        assert_eq!(col_name(0), "A");
        assert_eq!(col_name(25), "Z");
        assert_eq!(col_name(26), "AA");
        assert_eq!(col_name(MAX_COL), "XFD");
        assert_eq!(parse_cell("$W$52058").unwrap(), (52057, 22));
        assert_eq!(parse_cell("xfd1048576").unwrap(), (MAX_ROW, MAX_COL));
        assert!(parse_cell("A0").is_err());
        assert!(parse_cell("XFE1").is_err());
        assert_eq!(Area::parse("A1:W52058").unwrap().name(), "A1:W52058");
        let mut out = Vec::new();
        push_cell_name(&mut out, 9, 27);
        assert_eq!(out, b"AB10");
    }
}
