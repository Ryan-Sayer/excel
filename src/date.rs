//! Excel stores dates as numbers: days since 30 December 1899 (or 1 January 1904 in workbooks set to
//! the 1904 system), with the time of day as the fraction. These convert both ways.
//!
//! A date in a cell is that number plus a date *format*. Reading gives you
//! [`Value::Date(serial)`](crate::Value::Date); [`from_serial`] turns it into a calendar date. Writing
//! goes the other way: [`serial`] or [`serial_time`] make the number for a
//! [`CellValue::Date`](crate::write::CellValue::Date), and you give the cell a date format.
//!
//! ```
//! use excel::date::{from_serial, serial, serial_time};
//!
//! assert_eq!(serial(2026, 11, 1), 46327.0);
//! assert_eq!(serial_time(2026, 11, 1, 18, 0, 0.0), 46327.75);
//!
//! let d = from_serial(46327.75, false); // pass `book.is_1904()` for a real workbook
//! assert_eq!((d.year, d.month, d.day, d.hour), (2026, 11, 1, 18));
//! ```
//!
//! Excel counts a 29 February 1900 that never existed. These functions copy that, so serials from
//! 1 March 1900 on (every date you are likely to meet) match what Excel shows. See the
//! [guide chapter on dates](crate::guide::reading#dates-and-the-1904-system).

/// Days from 1970-01-01 to a civil date (proleptic Gregorian). Howard Hinnant's algorithm.
pub(crate) fn days_from_civil(y: i64, m: u32, d: u32) -> i64 {
    let y = if m <= 2 { y - 1 } else { y };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = y - era * 400;
    let mp = (m as i64 + 9) % 12;
    let doy = (153 * mp + 2) / 5 + d as i64 - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe - 719_468
}

/// The civil date of a day count from 1970-01-01.
pub(crate) fn civil_from_days(z: i64) -> (i64, u32, u32) {
    let z = z + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = z - era * 146_097;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = (doy - (153 * mp + 2) / 5 + 1) as u32;
    let m = if mp < 10 { mp + 3 } else { mp - 9 } as u32;
    (yoe + era * 400 + i64::from(m <= 2), m, d)
}

const EPOCH_1900: i64 = -25_569; // 1899-12-30 counted from 1970-01-01
const EPOCH_1904: i64 = -24_107; // 1904-01-01

/// The serial number Excel uses for a date (1900 date system, the default).
///
/// The month is 1 to 12 and the day 1 to 31. They are not checked: a date that does not exist, such
/// as 31 February, gives the number Excel would give for the day it spills into. Give the cell a date
/// format, or it shows the number.
///
/// ```
/// assert_eq!(excel::date::serial(2026, 11, 1), 46327.0);
/// ```
pub fn serial(year: i32, month: u32, day: u32) -> f64 {
    let days = days_from_civil(year as i64, month, day) - EPOCH_1900;
    // Excel counts a 29 February 1900 that never was, so dates before March 1900 sit one lower.
    (if days < 61 { days - 1 } else { days }) as f64
}

/// The serial number for a date and time of day, in the 1900 system. `second` may have a fraction.
///
/// ```
/// // 1 November 2026, 08:30
/// assert_eq!(excel::date::serial_time(2026, 11, 1, 8, 30, 0.0), 46327.0 + 8.5 / 24.0);
/// ```
pub fn serial_time(year: i32, month: u32, day: u32, hour: u32, minute: u32, second: f64) -> f64 {
    serial(year, month, day) + (hour as f64 * 3600.0 + minute as f64 * 60.0 + second) / 86_400.0
}

/// A date and time read back from a serial number.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct DateTime {
    /// The year.
    pub year: i32,
    /// The month, 1 to 12.
    pub month: u32,
    /// The day of the month, 1 to 31.
    pub day: u32,
    /// Hours, 0 to 23.
    pub hour: u32,
    /// Minutes, 0 to 59.
    pub minute: u32,
    /// Seconds, including any fraction.
    pub second: f64,
}

impl DateTime {
    /// The date as `YYYY-MM-DD`.
    ///
    /// ```
    /// assert_eq!(excel::date::from_serial(46327.5, false).ymd(), "2026-11-01");
    /// ```
    pub fn ymd(&self) -> String {
        format!("{:04}-{:02}-{:02}", self.year, self.month, self.day)
    }
}

/// Turns a serial number back into a date and time. `date1904` is true for workbooks on the 1904
/// system ([`Workbook::is_1904`](crate::Workbook::is_1904)).
///
/// The time is rounded to the millisecond, so `0.99999999` of a day reads as midnight of the next
/// day. A serial that is NaN, or far outside any date a file holds (beyond plus or minus a billion), is
/// clamped rather than overflowing. Whether the *cell* is a date is for you to know: any number can be
/// turned into a date here.
///
/// ```
/// let d = excel::date::from_serial(46327.5, false);
/// assert_eq!((d.year, d.month, d.day, d.hour), (2026, 11, 1, 12));
/// ```
pub fn from_serial(serial: f64, date1904: bool) -> DateTime {
    // Far outside any date a file holds (and NaN or infinity): clamp so the calendar maths can't overflow.
    let serial = if serial.is_nan() { 0.0 } else { serial.clamp(-1.0e9, 1.0e9) };
    let whole = serial.floor();
    let mut days = whole as i64;
    if date1904 {
        days += EPOCH_1904;
    } else {
        if (1..61).contains(&days) {
            days += 1;
        }
        days += EPOCH_1900;
    }
    let (y, m, d) = civil_from_days(days);
    // Round to the millisecond so 0.99999999 of a second reads as the next second.
    let ms = ((serial - whole) * 86_400_000.0).round() as i64;
    let (mut secs, frac) = (ms / 1000, (ms % 1000) as f64 / 1000.0);
    let hour = (secs / 3600) as u32;
    secs %= 3600;
    if hour >= 24 {
        let next = from_serial(whole + 1.0, date1904);
        return DateTime { hour: 0, minute: 0, second: 0.0, ..next };
    }
    DateTime { year: y as i32, month: m, day: d, hour, minute: (secs / 60) as u32, second: (secs % 60) as f64 + frac }
}

/// Reads an ISO 8601 date or date-time (`2026-11-01` or `2026-11-01T08:30:00`) into a serial number,
/// as found in cells of type `d`.
pub(crate) fn parse_iso(text: &str) -> Option<f64> {
    let b = text.as_bytes();
    if b.len() < 10 || b[4] != b'-' || b[7] != b'-' {
        return None;
    }
    let y: i32 = text.get(0..4)?.parse().ok()?;
    let m: u32 = text.get(5..7)?.parse().ok()?;
    let d: u32 = text.get(8..10)?.parse().ok()?;
    let mut value = serial(y, m, d);
    if b.len() >= 19 && (b[10] == b'T' || b[10] == b' ') {
        let h: u32 = text.get(11..13)?.parse().ok()?;
        let mi: u32 = text.get(14..16)?.parse().ok()?;
        let end = text[17..].find(|c: char| !(c.is_ascii_digit() || c == '.')).map_or(text.len(), |i| i + 17);
        let s: f64 = text.get(17..end)?.parse().ok()?;
        value += (h as f64 * 3600.0 + mi as f64 * 60.0 + s) / 86_400.0;
    }
    Some(value)
}

/// A serial number as a chrono date and time, to the millisecond. `None` for negative serials, NaN,
/// infinity and dates chrono can't hold. Needs the `chrono` feature. `date1904` is true for workbooks
/// on the 1904 system ([`Workbook::is_1904`](crate::Workbook::is_1904)).
///
/// ```
/// # #[cfg(feature = "chrono")] {
/// let dt = excel::date::to_chrono(46327.5, false).unwrap();
/// assert_eq!(dt.to_string(), "2026-11-01 12:00:00");
/// # }
/// ```
#[cfg(feature = "chrono")]
pub fn to_chrono(serial: f64, date1904: bool) -> Option<chrono::NaiveDateTime> {
    if !serial.is_finite() || serial < 0.0 {
        return None;
    }
    let d = from_serial(serial, date1904);
    let ms = (d.second * 1000.0).round() as u32;
    chrono::NaiveDate::from_ymd_opt(d.year, d.month, d.day)?.and_hms_milli_opt(d.hour, d.minute, ms / 1000, ms % 1000)
}

/// A serial number read as a length of time (Excel's `[h]:mm:ss`), to the millisecond. Needs the
/// `chrono` feature. `None` for NaN, infinity and lengths too large for chrono. The date system does
/// not matter for a length.
///
/// ```
/// # #[cfg(feature = "chrono")] {
/// assert_eq!(excel::date::to_chrono_duration(1.5).unwrap().num_hours(), 36);
/// # }
/// ```
#[cfg(feature = "chrono")]
pub fn to_chrono_duration(serial: f64) -> Option<chrono::TimeDelta> {
    if !serial.is_finite() {
        return None;
    }
    chrono::TimeDelta::try_milliseconds((serial * 86_400_000.0).round() as i64)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[cfg(feature = "chrono")]
    #[test]
    fn chrono_dates() {
        let dt = to_chrono(46327.25, false).unwrap();
        assert_eq!(dt.to_string(), "2026-11-01 06:00:00");
        assert_eq!(to_chrono(0.0, true).unwrap().to_string(), "1904-01-01 00:00:00");
        assert_eq!(to_chrono(-1.0, false), None);
        assert_eq!(to_chrono_duration(1.5).unwrap(), chrono::TimeDelta::hours(36));
    }

    #[test]
    fn known_serials() {
        assert_eq!(serial(1900, 1, 1), 1.0);
        assert_eq!(serial(1900, 2, 28), 59.0);
        assert_eq!(serial(1900, 3, 1), 61.0);
        assert_eq!(serial(2021, 1, 1), 44197.0);
        assert_eq!(serial(2021, 11, 26), 44526.0);
        for s in [1.0, 59.0, 61.0, 44197.0, 46327.25] {
            let d = from_serial(s, false);
            assert_eq!(serial_time(d.year, d.month, d.day, d.hour, d.minute, d.second), s);
        }
        assert_eq!(from_serial(0.0, true).ymd(), "1904-01-01");
        assert_eq!(parse_iso("2026-11-01T12:00:00"), Some(46327.5));
    }
}
