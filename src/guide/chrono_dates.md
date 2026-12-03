# chrono dates

With the `chrono` feature on, a [`Value`](crate::Value) can turn itself into a
[chrono](https://docs.rs/chrono) date, time or duration:

```sh
cargo add excel -F chrono
```

| Method | Gives | Meaning |
| --- | --- | --- |
| [`Value::as_datetime`](crate::Value::as_datetime) | `Option<NaiveDateTime>` | The date and time. |
| [`Value::as_date`](crate::Value::as_date) | `Option<NaiveDate>` | The date, ignoring the time of day. |
| [`Value::as_time`](crate::Value::as_time) | `Option<NaiveTime>` | The time of day, ignoring the date. |
| [`Value::as_duration`](crate::Value::as_duration) | `Option<TimeDelta>` | A length of time, as Excel shows with `[h]:mm:ss`. |

```rust
# #[cfg(feature = "chrono")] {
use excel::write::{CellValue, Format, Workbook as Writer};
use excel::Workbook;
# let bytes = {
#     let mut w = Writer::new();
#     let when = w.add_format(Format::new().num_format("yyyy-mm-dd hh:mm"));
#     let id = w.add_sheet("Data")?;
#     let serial = excel::date::serial_time(2026, 11, 1, 8, 30, 0.0);
#     w.sheet(id).write(0, 0, CellValue::Date(serial), Some(when))?.write(1, 0, "not a date", None)?;
#     w.to_bytes()?
# };

let book = Workbook::from_bytes(bytes)?;
let range = book.range("Data")?;

let cell = range.get(0, 0);
assert_eq!(cell.as_datetime().unwrap().to_string(), "2026-11-01 08:30:00");
assert_eq!(cell.as_date().unwrap().to_string(), "2026-11-01");
assert_eq!(cell.as_time().unwrap().to_string(), "08:30:00");

// Anything that is not a date or a number gives None.
assert_eq!(range.get(1, 0).as_datetime(), None);
# }
# Ok::<(), excel::Error>(())
```

## What counts as a date

- `Value::Date` and `Value::Number` both convert. Excel stores a date as a number and only the cell
  format says it is a date, so a plain number such as `46327.5` converts too. If you need to know
  the cell was formatted as a date, match on `Value::Date` first.
- Text, booleans, errors and empty cells give `None`.
- Negative serials, NaN and infinity give `None`, and so do dates chrono cannot hold.
- The result is to the **millisecond**. A time such as 08:29:59.9996 rounds up to 08:30:00.000.

## The 1904 date system

The methods on `Value` read the serial as the **1900 system**, because a `Value` does not know which
workbook it came from. For a workbook on the 1904 system
([`Workbook::is_1904`](crate::Workbook::is_1904)), convert the number yourself:

```rust
# #[cfg(feature = "chrono")] {
let is_1904 = true; // book.is_1904()
let serial = 0.0; // from a Value::Date(serial)
let when = excel::date::to_chrono(serial, is_1904).unwrap();
assert_eq!(when.to_string(), "1904-01-01 00:00:00");
# }
```

[`date::to_chrono`](crate::date::to_chrono) takes the serial and the system.
[`date::to_chrono_duration`](crate::date::to_chrono_duration) turns a serial into a length of time
(the system does not matter for a length).

## A duration

A cell formatted `[h]:mm:ss` holds a number of days, with a fraction for the part of a day. `1.5` is
36 hours:

```rust
# #[cfg(feature = "chrono")] {
use excel::Value;

let length = Value::Number(1.5).as_duration().unwrap();
assert_eq!(length.num_hours(), 36);
# }
```

## From chrono to Excel

There is no method that takes a chrono type, because the writer takes the serial number as an
`f64`. Convert with [`date::serial`](crate::date::serial) and
[`date::serial_time`](crate::date::serial_time), then write a `CellValue::Date` with a date format:

```rust
# #[cfg(feature = "chrono")] {
use chrono::{Datelike, NaiveDate, Timelike};
use excel::write::{CellValue, Format, Workbook};

let when = NaiveDate::from_ymd_opt(2026, 11, 1).unwrap().and_hms_opt(8, 30, 0).unwrap();
let serial = excel::date::serial_time(when.year(), when.month(), when.day(), when.hour(), when.minute(), f64::from(when.second()));

let mut book = Workbook::new();
let format = book.add_format(Format::new().num_format("yyyy-mm-dd hh:mm"));
let id = book.add_sheet("Dates")?;
book.sheet(id).write(0, 0, CellValue::Date(serial), Some(format))?;
# }
# Ok::<(), excel::Error>(())
```

See [Reading](crate::guide::reading#dates-and-the-1904-system) for the date system and the 1900 leap-year
quirk.
