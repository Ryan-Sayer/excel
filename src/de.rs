//! Rows into your own types with [serde](https://serde.rs) (the `serde` feature).
//!
//! The first row of a sheet is the headings, and each later row becomes one value of your type.
//! [`Range::deserialize`] does it for a sheet in memory; [`Row::headings`] and [`Row::deserialize`]
//! do it while streaming a sheet too big for memory. The
//! [guide chapter](crate::guide::serde) has more examples.
//!
//! ```
//! # #[cfg(feature = "serde")] {
//! #[derive(serde::Deserialize)]
//! struct Sale<'a> {
//!     #[serde(rename = "Customer")]
//!     customer: &'a str, // borrowed from the workbook, no copy
//!     #[serde(rename = "Amount")]
//!     amount: f64,
//!     #[serde(rename = "Note")]
//!     note: Option<String>, // empty cells are None
//! }
//! # let bytes = {
//! #     let mut w = excel::write::Workbook::new();
//! #     let id = w.add_sheet("Data")?;
//! #     let s = w.sheet(id);
//! #     s.write(0, 0, "Customer", None)?.write(0, 1, "Amount", None)?.write(0, 2, "Note", None)?;
//! #     s.write(1, 0, "Example Traders", None)?.write(1, 1, 710.49, None)?;
//! #     w.to_bytes()?
//! # };
//!
//! let book = excel::Workbook::from_bytes(bytes)?; // or Workbook::open("sales.xlsx")?
//! let range = book.range("Data")?;
//! for sale in range.deserialize::<Sale>() {
//!     let sale = sale?;
//!     assert_eq!((sale.customer, sale.amount, sale.note), ("Example Traders", 710.49, None));
//! }
//! # }
//! # Ok::<(), excel::Error>(())
//! ```
//!
//! The first row of the range holds the headings, and struct fields are matched to them by name
//! (use `#[serde(rename = "…")]` for headings that aren't valid Rust names). Tuples and `Vec`s take
//! the columns in order instead. Rows with nothing in them are skipped.
//!
//! How cells turn into values:
//! - numbers and dates go into any number type; a number with a fraction won't go into an integer;
//! - text that reads as a number goes into a number type too (`" 12.5 "` is fine);
//! - strings take anything, written as [`Value::to_text`] does;
//! - `Option` is `None` for an empty cell or empty text;
//! - `bool` takes TRUE/FALSE, 1/0 and the text `true`/`false`;
//! - a cell holding an error such as `#N/A` fails with a message saying so, whatever the field's type
//!   (even `Option`). A column you do not declare is ignored, so errors there do no harm, and a field
//!   of type [`serde::de::IgnoredAny`] accepts anything. To use such cells, read them yourself with
//!   [`Range::get`] and match on [`Value::Error`].

use std::fmt;
use std::marker::PhantomData;

use serde::de::value::BorrowedStrDeserializer;
use serde::de::{self, DeserializeSeed, Deserializer, IntoDeserializer, MapAccess, SeqAccess, Visitor};

use crate::read::{Range, Row, Value};
use crate::{Error, Result};

/// What went wrong turning one cell or row into a value.
#[derive(Debug)]
pub(crate) struct DeError(String);

impl fmt::Display for DeError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.0)
    }
}

impl std::error::Error for DeError {}

impl de::Error for DeError {
    fn custom<T: fmt::Display>(msg: T) -> Self {
        DeError(msg.to_string())
    }
}

fn row_error(row: u32, e: DeError) -> Error {
    Error::Deserialize { row: row + 1, message: e.0 }
}

/// A heading as written: trimmed text, so `" Amount "` matches `Amount`.
fn heading(v: Value<'_>) -> String {
    match v {
        Value::Text(t) => t.trim().to_string(),
        Value::Empty => String::new(),
        other => other.to_text(),
    }
}

// ---- one cell ------------------------------------------------------------------------------------

/// Deserialises one cell's value.
pub(crate) struct CellDeserializer<'de>(pub Value<'de>);

impl CellDeserializer<'_> {
    fn number(&self) -> Option<f64> {
        match self.0 {
            Value::Number(n) | Value::Date(n) => Some(n),
            Value::Text(t) => t.trim().parse().ok(),
            _ => None,
        }
    }

    fn integer(&self) -> Result<i128, DeError> {
        match self.0 {
            Value::Text(t) => {
                let t = t.trim();
                if let Ok(i) = t.parse::<i128>() {
                    return Ok(i);
                }
                self.whole(t.parse().ok())
            }
            _ => self.whole(self.number()),
        }
    }

    fn whole(&self, n: Option<f64>) -> Result<i128, DeError> {
        match n {
            Some(n) if n.fract() == 0.0 && n.is_finite() && n.abs() < 1.7e38 => Ok(n as i128),
            _ => Err(self.wanted("a whole number")),
        }
    }

    fn wanted(&self, what: &str) -> DeError {
        match self.0 {
            Value::Error(e) => DeError(format!("the cell holds {e}, not {what}")),
            Value::Empty => DeError(format!("the cell is empty, not {what}")),
            Value::Text(t) => DeError(format!("{t:?} is not {what}")),
            other => DeError(format!("{} is not {what}", other.to_text())),
        }
    }
}

macro_rules! integer {
    ($($method:ident $visit:ident $t:ty),*) => {$(
        fn $method<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
            let i = self.integer()?;
            let n = <$t>::try_from(i).map_err(|_| DeError(format!("{i} doesn't fit in {}", stringify!($t))))?;
            visitor.$visit(n)
        }
    )*};
}

impl<'de> Deserializer<'de> for CellDeserializer<'de> {
    type Error = DeError;

    fn deserialize_any<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        match self.0 {
            Value::Empty => visitor.visit_unit(),
            Value::Number(n) | Value::Date(n) => visitor.visit_f64(n),
            Value::Text(t) => visitor.visit_borrowed_str(t),
            Value::Bool(b) => visitor.visit_bool(b),
            Value::Error(_) => Err(self.wanted("a value")),
        }
    }

    fn deserialize_bool<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        match self.0 {
            Value::Bool(b) => visitor.visit_bool(b),
            Value::Number(n) if n == 0.0 || n == 1.0 => visitor.visit_bool(n == 1.0),
            Value::Text(t) if t.trim().eq_ignore_ascii_case("true") => visitor.visit_bool(true),
            Value::Text(t) if t.trim().eq_ignore_ascii_case("false") => visitor.visit_bool(false),
            _ => Err(self.wanted("TRUE or FALSE")),
        }
    }

    integer!(
        deserialize_i8 visit_i8 i8, deserialize_i16 visit_i16 i16, deserialize_i32 visit_i32 i32,
        deserialize_i64 visit_i64 i64, deserialize_i128 visit_i128 i128,
        deserialize_u8 visit_u8 u8, deserialize_u16 visit_u16 u16, deserialize_u32 visit_u32 u32,
        deserialize_u64 visit_u64 u64, deserialize_u128 visit_u128 u128
    );

    fn deserialize_f32<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        let n = self.number().ok_or_else(|| self.wanted("a number"))?;
        visitor.visit_f32(n as f32)
    }

    fn deserialize_f64<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        let n = self.number().ok_or_else(|| self.wanted("a number"))?;
        visitor.visit_f64(n)
    }

    fn deserialize_char<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        let text = self.0.to_text();
        let mut chars = text.chars();
        match (chars.next(), chars.next()) {
            (Some(c), None) => visitor.visit_char(c),
            _ => Err(self.wanted("one character")),
        }
    }

    fn deserialize_str<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        match self.0 {
            Value::Text(t) => visitor.visit_borrowed_str(t),
            Value::Empty => visitor.visit_borrowed_str(""),
            Value::Error(_) => Err(self.wanted("text")),
            other => visitor.visit_string(other.to_text()),
        }
    }

    fn deserialize_string<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        self.deserialize_str(visitor)
    }

    fn deserialize_option<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        match self.0 {
            Value::Empty => visitor.visit_none(),
            Value::Text(t) if t.trim().is_empty() => visitor.visit_none(),
            _ => visitor.visit_some(self),
        }
    }

    fn deserialize_unit<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        visitor.visit_unit()
    }

    fn deserialize_newtype_struct<V: Visitor<'de>>(self, _name: &'static str, visitor: V) -> Result<V::Value, DeError> {
        visitor.visit_newtype_struct(self)
    }

    fn deserialize_enum<V: Visitor<'de>>(
        self,
        _name: &'static str,
        _variants: &'static [&'static str],
        visitor: V,
    ) -> Result<V::Value, DeError> {
        match self.0 {
            Value::Text(t) => visitor.visit_enum(BorrowedStrDeserializer::new(t.trim())),
            _ => Err(self.wanted("text naming a variant")),
        }
    }

    fn deserialize_ignored_any<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        visitor.visit_unit()
    }

    serde::forward_to_deserialize_any! {
        bytes byte_buf unit_struct seq tuple tuple_struct map struct identifier
    }
}

// ---- one row -------------------------------------------------------------------------------------

/// Deserialises a row: a map from heading to cell, or a sequence of cells.
struct RowDeserializer<'a, 'de> {
    headings: &'a [String],
    values: &'a [Value<'de>],
}

impl<'de> Deserializer<'de> for RowDeserializer<'_, 'de> {
    type Error = DeError;

    fn deserialize_any<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        visitor.visit_map(RowMap { headings: self.headings, values: self.values, at: 0 })
    }

    fn deserialize_seq<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        visitor.visit_seq(RowSeq { values: self.values.iter() })
    }

    fn deserialize_tuple<V: Visitor<'de>>(self, _len: usize, visitor: V) -> Result<V::Value, DeError> {
        self.deserialize_seq(visitor)
    }

    fn deserialize_tuple_struct<V: Visitor<'de>>(self, _name: &'static str, _len: usize, visitor: V) -> Result<V::Value, DeError> {
        self.deserialize_seq(visitor)
    }

    fn deserialize_option<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        visitor.visit_some(self)
    }

    fn deserialize_newtype_struct<V: Visitor<'de>>(self, _name: &'static str, visitor: V) -> Result<V::Value, DeError> {
        visitor.visit_newtype_struct(self)
    }

    fn deserialize_ignored_any<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, DeError> {
        visitor.visit_unit()
    }

    serde::forward_to_deserialize_any! {
        bool i8 i16 i32 i64 i128 u8 u16 u32 u64 u128 f32 f64 char str string bytes byte_buf unit
        unit_struct map struct enum identifier
    }
}

struct RowMap<'a, 'de> {
    headings: &'a [String],
    values: &'a [Value<'de>],
    at: usize,
}

impl<'de> MapAccess<'de> for RowMap<'_, 'de> {
    type Error = DeError;

    fn next_key_seed<K: DeserializeSeed<'de>>(&mut self, seed: K) -> Result<Option<K::Value>, DeError> {
        // Columns without a heading can't be named, so they're passed over.
        while let Some(h) = self.headings.get(self.at) {
            if !h.is_empty() {
                return seed.deserialize(h.as_str().into_deserializer()).map(Some);
            }
            self.at += 1;
        }
        Ok(None)
    }

    fn next_value_seed<V: DeserializeSeed<'de>>(&mut self, seed: V) -> Result<V::Value, DeError> {
        let i = self.at;
        self.at += 1;
        let value = self.values.get(i).copied().unwrap_or(Value::Empty);
        seed.deserialize(CellDeserializer(value)).map_err(|e| DeError(format!("column {:?}: {e}", self.headings[i])))
    }
}

struct RowSeq<'a, 'de> {
    values: std::slice::Iter<'a, Value<'de>>,
}

impl<'de> SeqAccess<'de> for RowSeq<'_, 'de> {
    type Error = DeError;

    fn next_element_seed<T: DeserializeSeed<'de>>(&mut self, seed: T) -> Result<Option<T::Value>, DeError> {
        self.values.next().map(|v| seed.deserialize(CellDeserializer(*v))).transpose()
    }
}

// ---- public entry points -------------------------------------------------------------------------

/// The rows of a [`Range`] as `T`, from [`Range::deserialize`]: an iterator of `Result<T>`, one for
/// each row after the headings. Rows with nothing in them are skipped. After an error the iterator
/// carries on with the next row.
pub struct RangeRows<'de, T> {
    range: &'de Range<'de>,
    headings: Vec<String>,
    values: Vec<Value<'de>>,
    next: usize,
    first_row: u32,
    _t: PhantomData<T>,
}

impl<'de, T: de::Deserialize<'de>> Iterator for RangeRows<'de, T> {
    type Item = Result<T>;

    fn next(&mut self) -> Option<Self::Item> {
        let width = self.range.width();
        while self.next < self.range.height() {
            let r = self.next;
            self.next += 1;
            self.values.clear();
            self.values.extend((0..width).map(|c| self.range.at(r, c)));
            if self.values.iter().all(Value::is_empty) {
                continue;
            }
            let row = RowDeserializer { headings: &self.headings, values: &self.values };
            return Some(T::deserialize(row).map_err(|e| row_error(self.first_row + r as u32, e)));
        }
        None
    }
}

impl<'wb> Range<'wb> {
    /// Each row after the first as a `T`, with the first row's headings naming the columns.
    /// Needs the `serde` feature; see [the module docs](crate::de) for how cells convert.
    ///
    /// `T` may borrow text from the workbook (`&str` fields) instead of copying it. Collect into
    /// `excel::Result<Vec<T>>` to stop at the first bad row, or loop and handle each `Result`. An
    /// error is [`Error::Deserialize`], with the row as Excel numbers it and the column named.
    ///
    /// Struct fields are matched to the headings by name (trimmed); tuples and `Vec`s take the columns
    /// in order. For a range made with [`Workbook::range_in`](crate::Workbook::range_in), the first row
    /// of the area is the headings.
    ///
    /// ```
    /// use serde::Deserialize;
    /// # let bytes = {
    /// #     let mut w = excel::write::Workbook::new();
    /// #     let id = w.add_sheet("Data")?;
    /// #     let s = w.sheet(id);
    /// #     s.write(0, 0, "Item", None)?.write(0, 1, "Qty", None)?;
    /// #     s.write(1, 0, "Pen", None)?.write(1, 1, 3.0, None)?;
    /// #     s.write(2, 0, "Ruler", None)?.write(2, 1, 2.5, None)?;
    /// #     w.to_bytes()?
    /// # };
    /// #[derive(Deserialize)]
    /// struct Line<'a> {
    ///     #[serde(rename = "Item")]
    ///     item: &'a str,
    ///     #[serde(rename = "Qty")]
    ///     qty: f64,
    /// }
    ///
    /// let book = excel::Workbook::from_bytes(bytes)?;
    /// let range = book.range("Data")?;
    /// let lines: Vec<Line> = range.deserialize().collect::<excel::Result<_>>()?;
    /// assert_eq!((lines[1].item, lines[1].qty), ("Ruler", 2.5));
    ///
    /// // By position, into tuples:
    /// let pairs: Vec<(String, f64)> = range.deserialize().collect::<excel::Result<_>>()?;
    /// assert_eq!(pairs[0], ("Pen".to_string(), 3.0));
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn deserialize<'de, T: de::Deserialize<'de>>(&'de self) -> RangeRows<'de, T>
    where
        'wb: 'de,
    {
        let width = self.width();
        let headings = if self.height() > 0 { (0..width).map(|c| heading(self.at(0, c))).collect() } else { Vec::new() };
        RangeRows {
            range: self,
            headings,
            values: Vec::with_capacity(width),
            next: 1,
            first_row: self.area().map_or(0, |a| a.first_row),
            _t: PhantomData,
        }
    }
}

impl<'r> Row<'r> {
    /// The row's cells as headings, one per column from column A: trimmed text, `""` for empty
    /// cells. Read a sheet's heading row with this, then pass it to [`Row::deserialize`] for each
    /// row after it. Needs the `serde` feature.
    ///
    /// ```
    /// # let bytes = {
    /// #     let mut w = excel::write::Workbook::new();
    /// #     let id = w.add_sheet("Data")?;
    /// #     w.sheet(id).write(0, 0, " Item ", None)?.write(0, 2, "Qty", None)?;
    /// #     w.to_bytes()?
    /// # };
    /// let book = excel::Workbook::from_bytes(bytes)?;
    /// let mut rows = book.rows("Data")?;
    /// let headings = rows.next_row()?.expect("a heading row").headings();
    /// assert_eq!(headings, ["Item", "", "Qty"]);
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn headings(&self) -> Vec<String> {
        let last = self.cells().last().map_or(0, |c| usize::from(c.col) + 1);
        (0..last).map(|c| heading(self.get(c as u16))).collect()
    }

    /// The row as a `T`, its columns named by `headings` (from [`Row::headings`]; index 0 is
    /// column A). This is for streaming big sheets with [`Workbook::rows`](crate::Workbook::rows);
    /// for a sheet that fits in memory, [`Range::deserialize`] is simpler. Needs the `serde` feature.
    ///
    /// `&str` fields borrow from the row, so use them before asking for the next row. Blank rows are
    /// not skipped here. Errors are [`Error::Deserialize`] with the row number as Excel shows it.
    ///
    /// ```
    /// use serde::Deserialize;
    /// # let bytes = {
    /// #     let mut w = excel::write::Workbook::new();
    /// #     let id = w.add_sheet("Data")?;
    /// #     let s = w.sheet(id);
    /// #     s.write(0, 0, "Item", None)?.write(0, 1, "Qty", None)?;
    /// #     s.write(1, 0, "Pen", None)?.write(1, 1, 3.0, None)?;
    /// #     s.write(2, 0, "Ruler", None)?.write(2, 1, 12.0, None)?;
    /// #     w.to_bytes()?
    /// # };
    /// #[derive(Deserialize)]
    /// struct Line {
    ///     #[serde(rename = "Qty")]
    ///     qty: u32,
    /// }
    ///
    /// let book = excel::Workbook::from_bytes(bytes)?;
    /// let mut rows = book.rows("Data")?;
    /// let headings = rows.next_row()?.expect("a heading row").headings();
    /// let mut total = 0;
    /// while let Some(row) = rows.next_row()? {
    ///     let line: Line = row.deserialize(&headings)?;
    ///     total += line.qty;
    /// }
    /// assert_eq!(total, 15);
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn deserialize<T: de::Deserialize<'r>>(&self, headings: &[String]) -> Result<T> {
        let mut values = vec![Value::Empty; headings.len()];
        for cell in self.cells() {
            if let Some(v) = values.get_mut(usize::from(cell.col)) {
                *v = cell.value;
            }
        }
        T::deserialize(RowDeserializer { headings, values: &values }).map_err(|e| row_error(self.index, e))
    }
}
