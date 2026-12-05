//! Writing a sheet of a new workbook as CSV.

use std::path::Path;

use super::sheet::{Cached, Data};
use super::{SheetId, Workbook};
use crate::csv::{CsvWriteOptions, emit};
use crate::error::{Error, Result};
use crate::read::Value;

impl Workbook {
    /// One sheet as CSV bytes (UTF-8), with the options you give. The cells are written the way
    /// [`Range::to_csv`](crate::Range::to_csv) writes a range read from a file: starting at the
    /// sheet's first used cell, every row as wide as the sheet, a formula by the result you gave it,
    /// a number whose format shows a date as a date. Formats, merges, notes and the rest are left out.
    ///
    /// Unlike [`to_bytes`](Workbook::to_bytes) this does not use up the workbook: you can write
    /// several sheets one after another.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for invalid options ([`CsvWriteOptions::validate`]).
    ///
    /// ```
    /// use excel::{CsvWriteOptions, write::Workbook};
    ///
    /// let mut book = Workbook::new();
    /// let a = book.add_sheet("A")?;
    /// let b = book.add_sheet("B")?;
    /// book.sheet(a).write(0, 0, "one", None)?;
    /// book.sheet(b).write(0, 0, "two", None)?.write(0, 1, 2, None)?;
    ///
    /// let opts = CsvWriteOptions::new().delimiter(b';');
    /// assert_eq!(book.sheet_to_csv_bytes(a, &opts)?, b"one\r\n");
    /// assert_eq!(book.sheet_to_csv_bytes(b, &opts)?, b"two;2\r\n");
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn sheet_to_csv_bytes(&self, sheet: SheetId, options: &CsvWriteOptions) -> Result<Vec<u8>> {
        options.validate()?;
        let sheet = &self.sheets[sheet.0];

        // The cells in reading order. A later write to a cell wins, so keep the last of each.
        let mut order: Vec<usize> = (0..sheet.cells.len()).collect();
        order.sort_by_key(|&i| (sheet.cells[i].row, sheet.cells[i].col));
        let mut unique: Vec<usize> = Vec::with_capacity(order.len());
        for i in order {
            match unique.last() {
                Some(&p) if (sheet.cells[p].row, sheet.cells[p].col) == (sheet.cells[i].row, sheet.cells[i].col) => {
                    *unique.last_mut().unwrap() = i
                }
                _ => unique.push(i),
            }
        }

        // Rich text is held as runs; join them. Everything else is borrowed from the sheet.
        let rich: Vec<String> = sheet.rich.iter().map(|runs| runs.iter().map(|(t, _)| t.as_str()).collect()).collect();
        let value = |i: usize| -> Value<'_> {
            let cell = &sheet.cells[i];
            let date = self.styles.is_date(cell.style);
            let number = |n: f64| if date { Value::Date(n) } else { Value::Number(n) };
            match cell.data {
                Data::Number(n) => number(n),
                Data::Text(id) => Value::Text(&sheet.texts.items[id as usize]),
                Data::Rich(id) => Value::Text(&rich[id as usize]),
                Data::Bool(b) => Value::Bool(b),
                Data::Blank => Value::Empty,
                Data::Error(e) => Value::Error(e),
                Data::Formula { cached, .. } => match cached {
                    Cached::None => Value::Empty,
                    Cached::Number(n) => number(n),
                    Cached::Text(id) => Value::Text(&sheet.results.items[id as usize]),
                    Cached::Bool(b) => Value::Bool(b),
                    Cached::Error(e) => Value::Error(e),
                },
            }
        };

        // The smallest rectangle holding a cell with something in it, as a read range would.
        let filled: Vec<usize> = unique.into_iter().filter(|&i| !value(i).is_empty()).collect();
        let mut out = Vec::new();
        if filled.is_empty() {
            emit(&mut out, options, false, 0, 0, |_, _| {})?;
            return Ok(out);
        }
        let first_row = filled.iter().map(|&i| sheet.cells[i].row).min().unwrap_or(0);
        let last_row = filled.iter().map(|&i| sheet.cells[i].row).max().unwrap_or(0);
        let first_col = filled.iter().map(|&i| sheet.cells[i].col).min().unwrap_or(0);
        let last_col = filled.iter().map(|&i| sheet.cells[i].col).max().unwrap_or(0);
        let (height, width) = ((last_row - first_row) as usize + 1, usize::from(last_col - first_col) + 1);

        let mut next = 0;
        emit(&mut out, options, false, height, width, |r, row| {
            row.clear();
            row.resize(width, Value::Empty);
            while let Some(&i) = filled.get(next) {
                let cell = &sheet.cells[i];
                if (cell.row - first_row) as usize != r {
                    break;
                }
                row[usize::from(cell.col - first_col)] = value(i);
                next += 1;
            }
        })?;
        Ok(out)
    }

    /// The workbook's one sheet as CSV bytes, with default options. What
    /// [`to_bytes_as`](Workbook::to_bytes_as) does for [`FileFormat::Csv`](crate::FileFormat::Csv).
    pub(crate) fn single_sheet_csv(&self) -> Result<Vec<u8>> {
        match self.sheets.len() {
            0 => Ok(Vec::new()),
            1 => self.sheet_to_csv_bytes(SheetId(0), &CsvWriteOptions::default()),
            n => Err(Error::Unsupported(format!(
                "a CSV file holds one sheet and this workbook has {n}; write one with sheet_to_csv_bytes or save_sheet_csv"
            ))),
        }
    }

    /// Writes one sheet to a CSV file, replacing it if it exists. See
    /// [`sheet_to_csv_bytes`](Workbook::sheet_to_csv_bytes). Use [`CsvWriteOptions::for_excel`] for
    /// a file Excel is to open.
    ///
    /// # Errors
    ///
    /// Those of [`sheet_to_csv_bytes`](Workbook::sheet_to_csv_bytes), and [`Error::Io`] if the file
    /// cannot be written.
    pub fn save_sheet_csv(&self, sheet: SheetId, path: impl AsRef<Path>, options: &CsvWriteOptions) -> Result<()> {
        crate::edit::save_atomically(path.as_ref(), &self.sheet_to_csv_bytes(sheet, options)?)
    }
}
