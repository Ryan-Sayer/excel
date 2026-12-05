//! Deciding whether a field of text is really a number, a boolean or a date.

/// What a field of text turned out to be.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum Inferred {
    Number(f64),
    Bool(bool),
    /// A date or date and time, as a serial number.
    Date(f64),
}

/// Guesses what an unquoted field is. `None` means text.
///
/// Leading and trailing spaces are ignored for the guess (the text itself is kept as it is).
pub(crate) fn classify(field: &str, decimal_comma: bool) -> Option<Inferred> {
    let s = field.trim_matches(' ');
    let first = *s.as_bytes().first()?;
    match first {
        b'0'..=b'9' => {
            // A date starts with four digits and a dash.
            if let Some(d) = date(s) {
                return Some(Inferred::Date(d));
            }
            number(s, decimal_comma).map(Inferred::Number)
        }
        b'-' | b'.' => number(s, decimal_comma).map(Inferred::Number),
        b',' if decimal_comma => number(s, true).map(Inferred::Number),
        b't' | b'T' | b'f' | b'F' => {
            if s.eq_ignore_ascii_case("true") {
                Some(Inferred::Bool(true))
            } else if s.eq_ignore_ascii_case("false") {
                Some(Inferred::Bool(false))
            } else {
                None
            }
        }
        _ => None,
    }
}

/// A plain decimal number: optional minus, digits with an optional decimal point, optional exponent.
/// Not a number: a leading plus, thousands separators, `inf` and `nan`, a number with a leading zero
/// (`007`, `00.5`; but `0.5` is fine), and a whole number of more than 15 digits (an ID or a phone
/// number, which a double cannot hold exactly).
fn number(s: &str, decimal_comma: bool) -> Option<f64> {
    let b = s.as_bytes();
    let point = if decimal_comma { b',' } else { b'.' };
    let digits_from = |mut i: usize| {
        while b.get(i).is_some_and(u8::is_ascii_digit) {
            i += 1;
        }
        i
    };
    let int_start = usize::from(b.first() == Some(&b'-'));
    let mut i = digits_from(int_start);
    let int_digits = i - int_start;
    let mut has_point = false;
    let mut frac_digits = 0;
    if b.get(i) == Some(&point) {
        has_point = true;
        let from = i + 1;
        i = digits_from(from);
        frac_digits = i - from;
    }
    if int_digits + frac_digits == 0 || (int_digits > 1 && b[int_start] == b'0') {
        return None;
    }
    let mut has_exponent = false;
    if matches!(b.get(i), Some(b'e' | b'E')) {
        let mut j = i + 1;
        if matches!(b.get(j), Some(b'+' | b'-')) {
            j += 1;
        }
        let end = digits_from(j);
        if end == j {
            return None;
        }
        has_exponent = true;
        i = end;
    }
    if i != b.len() || (!has_point && !has_exponent && int_digits > 15) {
        return None;
    }
    let n: f64 = if point == b',' { s.replace(',', ".").parse().ok()? } else { s.parse().ok()? };
    // Minus zero is just zero in a spreadsheet.
    n.is_finite().then_some(if n == 0.0 { 0.0 } else { n })
}

fn days_in_month(year: i32, month: u32) -> u32 {
    match month {
        2 if year % 4 == 0 && (year % 100 != 0 || year % 400 == 0) => 29,
        2 => 28,
        4 | 6 | 9 | 11 => 30,
        _ => 31,
    }
}

fn two(b: &[u8], at: usize) -> Option<u32> {
    match (b.get(at)?, b.get(at + 1)?) {
        (a @ b'0'..=b'9', c @ b'0'..=b'9') => Some(u32::from(a - b'0') * 10 + u32::from(c - b'0')),
        _ => None,
    }
}

/// `yyyy-mm-dd`, or with a time after a space or `T`: `hh:mm`, `hh:mm:ss` or `hh:mm:ss.fff`. The date
/// must exist (not 30 February) and the year be 1900 to 9999, the years a spreadsheet can hold.
fn date(s: &str) -> Option<f64> {
    let b = s.as_bytes();
    if b.len() < 10 || b[4] != b'-' || b[7] != b'-' {
        return None;
    }
    let year = i32::try_from(two(b, 0)? * 100 + two(b, 2)?).ok()?;
    let (month, day) = (two(b, 5)?, two(b, 8)?);
    if !(1900..=9999).contains(&year) || !(1..=12).contains(&month) || day < 1 || day > days_in_month(year, month) {
        return None;
    }
    if b.len() == 10 {
        return Some(crate::date::serial(year, month, day));
    }
    if !matches!(b[10], b' ' | b'T') || b.len() < 16 || b[13] != b':' {
        return None;
    }
    let (hour, minute) = (two(b, 11)?, two(b, 14)?);
    let mut second = 0.0;
    match b.len() {
        16 => {}
        19.. if b[16] == b':' => {
            let whole = two(b, 17)?;
            if whole > 59 {
                return None;
            }
            second = f64::from(whole);
            if b.len() > 19 {
                if b[19] != b'.' || b.len() == 20 || !b[20..].iter().all(u8::is_ascii_digit) {
                    return None;
                }
                second += s[19..].parse::<f64>().ok()?;
            }
        }
        _ => return None,
    }
    (hour < 24 && minute < 60).then(|| crate::date::serial_time(year, month, day, hour, minute, second))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn num(s: &str) -> Option<f64> {
        match classify(s, false) {
            Some(Inferred::Number(n)) => Some(n),
            _ => None,
        }
    }

    #[test]
    fn numbers() {
        assert_eq!(num("12"), Some(12.0));
        assert_eq!(num("-12.5"), Some(-12.5));
        assert_eq!(num(".5"), Some(0.5));
        assert_eq!(num("0.5"), Some(0.5));
        assert_eq!(num("1e3"), Some(1000.0));
        assert_eq!(num("-2.5E-1"), Some(-0.25));
        assert_eq!(num(" 7 "), Some(7.0));
        assert_eq!(num("-0"), Some(0.0));
        assert_eq!(num("123456789012345"), Some(123456789012345.0));
    }

    #[test]
    fn not_numbers() {
        for s in [
            "007",
            "-007",
            "00.5",
            "+5",
            "1,234",
            "1_000",
            "inf",
            "NaN",
            "1e",
            "1e+",
            "-",
            ".",
            "12abc",
            "0x10",
            "1234567890123456",
            "082 123 4567",
        ] {
            assert_eq!(num(s), None, "{s}");
        }
        // A long decimal is still a number.
        assert!(num("0.12345678901234567").is_some());
    }

    #[test]
    fn decimal_comma() {
        assert_eq!(classify("12,5", true), Some(Inferred::Number(12.5)));
        assert_eq!(classify("12,5", false), None);
        assert_eq!(classify("12.5", true), None);
    }

    #[test]
    fn booleans() {
        assert_eq!(classify("TRUE", false), Some(Inferred::Bool(true)));
        assert_eq!(classify("false", false), Some(Inferred::Bool(false)));
        assert_eq!(classify("truth", false), None);
    }

    #[test]
    fn dates() {
        assert_eq!(classify("2026-11-01", false), Some(Inferred::Date(46327.0)));
        assert_eq!(classify("2026-11-01 12:00", false), Some(Inferred::Date(46327.5)));
        assert_eq!(classify("2026-11-01T12:00:00", false), Some(Inferred::Date(46327.5)));
        assert!(matches!(classify("2026-11-01 08:30:15.5", false), Some(Inferred::Date(_))));
        for s in [
            "2026-02-30",
            "2025-02-29",
            "2026-13-01",
            "2026-11-01 24:00",
            "2026-11-01 12:60",
            "2026-11-01Z",
            "2026-11-01 12:00:00+02:00",
            "1899-12-31",
            "26-11-01",
            "2026/11/01",
            "2026-11-01 12",
        ] {
            assert_eq!(classify(s, false), None, "{s}");
        }
        assert!(classify("2028-02-29", false).is_some());
    }
}
