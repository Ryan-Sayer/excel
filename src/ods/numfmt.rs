//! Number formats between the `number:*-style` elements of an `.ods` and Excel's format codes.

use crate::error::{Error, Result};
use crate::xml::Tag;

// ---------------------------------------------------------------------------------------------------
// Reading: an ODS data style becomes an Excel format code.
// ---------------------------------------------------------------------------------------------------

/// Builds an Excel format code from the children of one data style.
pub(crate) struct Builder {
    code: String,
    /// `number:truncate-on-overflow="false"`: hours, minutes and seconds count past their usual limit.
    elapsed: bool,
    /// Whether any element has been added (so the elapsed bracket goes on the first time unit only).
    time_units: usize,
    /// The style a `style:map` says to use for positive values.
    pub positive: Option<String>,
}

fn attr_usize(t: &Tag<'_>, name: &[u8]) -> Option<usize> {
    t.attr_str(name).and_then(|v| v.trim().parse().ok())
}

fn long(t: &Tag<'_>) -> bool {
    t.attr(b"style") == Some(b"long")
}

/// Text in a format code: separators stay as they are, anything else is quoted.
fn literal(text: &str, out: &mut String) {
    if text.chars().all(|c| matches!(c, ' ' | '-' | '/' | ':' | '.' | ',' | '(' | ')' | '%' | '+' | '$')) {
        out.push_str(text);
    } else if text.contains('"') {
        for c in text.chars() {
            out.push('\\');
            out.push(c);
        }
    } else {
        out.push('"');
        out.push_str(text);
        out.push('"');
    }
}

impl Builder {
    pub fn new(elapsed: bool) -> Self {
        Builder { code: String::new(), elapsed, time_units: 0, positive: None }
    }

    pub fn text(&mut self, text: &str) {
        literal(text, &mut self.code);
    }

    pub fn currency_symbol(&mut self, text: &str) {
        if text.is_empty() {
            return;
        }
        self.code.push('"');
        self.code.push_str(&text.replace('"', ""));
        self.code.push('"');
    }

    fn time_unit(&mut self, unit: &str) {
        let bracket = self.elapsed && self.time_units == 0;
        self.time_units += 1;
        if bracket {
            self.code.push('[');
        }
        self.code.push_str(unit);
        if bracket {
            self.code.push(']');
        }
    }

    /// One child element of a data style, by its local name.
    pub fn element(&mut self, name: &[u8], t: &Tag<'_>) {
        let c = &mut self.code;
        match name {
            b"number" => {
                let min_int = attr_usize(t, b"min-integer-digits").unwrap_or(1).min(30);
                let places = attr_usize(t, b"decimal-places").map(|n| n.min(30));
                let grouping = t.attr(b"grouping") == Some(b"true");
                if places.is_none() && !grouping {
                    c.push_str("General");
                    return;
                }
                if grouping {
                    if min_int <= 1 {
                        c.push_str("#,##0");
                    } else {
                        c.push_str("#,");
                        c.push_str(&"0".repeat(min_int));
                    }
                } else {
                    c.push_str(&"0".repeat(min_int.max(1)));
                }
                if let Some(n) = places.filter(|&n| n > 0) {
                    c.push('.');
                    c.push_str(&"0".repeat(n));
                }
                match t.attr_str(b"display-factor").and_then(|v| v.trim().parse::<u64>().ok()) {
                    Some(1_000) => c.push(','),
                    Some(1_000_000) => c.push_str(",,"),
                    _ => {}
                }
            }
            b"scientific-number" => {
                c.push_str(&"0".repeat(attr_usize(t, b"min-integer-digits").unwrap_or(1).clamp(1, 30)));
                if let Some(n) = attr_usize(t, b"decimal-places").filter(|&n| n > 0) {
                    c.push('.');
                    c.push_str(&"0".repeat(n.min(30)));
                }
                c.push_str("E+");
                c.push_str(&"0".repeat(attr_usize(t, b"min-exponent-digits").unwrap_or(2).clamp(1, 10)));
            }
            b"fraction" => {
                let whole = attr_usize(t, b"min-integer-digits").unwrap_or(0);
                if whole > 0 {
                    c.push_str("# ");
                }
                c.push_str(&"?".repeat(attr_usize(t, b"min-numerator-digits").unwrap_or(1).clamp(1, 10)));
                c.push('/');
                match attr_usize(t, b"denominator-value").filter(|&d| d > 0) {
                    Some(d) => c.push_str(&d.to_string()),
                    None => c.push_str(&"?".repeat(attr_usize(t, b"min-denominator-digits").unwrap_or(1).clamp(1, 10))),
                }
            }
            b"day" => c.push_str(if long(t) { "dd" } else { "d" }),
            b"day-of-week" => c.push_str(if long(t) { "dddd" } else { "ddd" }),
            b"month" => {
                let textual = t.attr(b"textual") == Some(b"true");
                c.push_str(match (textual, long(t)) {
                    (true, true) => "mmmm",
                    (true, false) => "mmm",
                    (false, true) => "mm",
                    (false, false) => "m",
                });
            }
            b"year" => c.push_str(if long(t) { "yyyy" } else { "yy" }),
            b"hours" => self.time_unit(if long(t) { "hh" } else { "h" }),
            b"minutes" => self.time_unit(if long(t) { "mm" } else { "m" }),
            b"seconds" => {
                let places = attr_usize(t, b"decimal-places").unwrap_or(0).min(9);
                self.time_unit(if long(t) { "ss" } else { "s" });
                if places > 0 {
                    self.code.push('.');
                    self.code.push_str(&"0".repeat(places));
                }
            }
            b"am-pm" => c.push_str("AM/PM"),
            b"quarter" => c.push_str("\"Q\"0"),
            b"text-content" => c.push('@'),
            b"boolean" => c.push_str("General"),
            b"map" => {
                // The positive branch of a style written as its negative half.
                let when = t.attr_str(b"condition").unwrap_or_default();
                if self.positive.is_none() && when.starts_with("value()>") {
                    self.positive = t.attr_str(b"apply-style-name").map(|s| s.into_owned());
                }
            }
            _ => {}
        }
    }

    pub fn finish(self) -> String {
        if self.code.is_empty() { "General".to_string() } else { self.code }
    }
}

// ---------------------------------------------------------------------------------------------------
// Writing: an Excel format code becomes the data style elements of an ODS.
// ---------------------------------------------------------------------------------------------------

/// What a format code shows, which decides how a cell's value is written.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Kind {
    Number,
    Percent,
    Date,
    Time,
    Text,
}

/// A converted format code: the XML of its style (or styles) and what kind of values it shows.
pub(crate) struct DataStyle {
    pub xml: String,
    pub kind: Kind,
}

#[derive(Debug, Clone, PartialEq)]
enum Tok {
    Text(String),
    Number {
        min_int: usize,
        places: usize,
        grouping: bool,
        factor: u32,
    },
    Sci {
        min_int: usize,
        places: usize,
        exp: usize,
    },
    Percent,
    Currency(String),
    Day(usize),
    /// An `m`: month or minutes, settled once the neighbours are known.
    M(usize),
    Month(usize),
    Minutes {
        long: bool,
        elapsed: bool,
    },
    Year(usize),
    Hours {
        long: bool,
        elapsed: bool,
    },
    Seconds {
        long: bool,
        elapsed: bool,
        places: usize,
    },
    AmPm,
    TextContent,
}

fn unsupported(code: &str, what: &str) -> Error {
    Error::Unsupported(format!("the number format {code:?} uses {what}, which cannot be written to an .ods"))
}

/// One section of a format code (the text between semicolons outside quotes).
fn sections(code: &str) -> Vec<&str> {
    let mut out = Vec::new();
    let mut start = 0;
    let mut quote = false;
    let mut skip = false;
    for (i, c) in code.char_indices() {
        if skip {
            skip = false;
            continue;
        }
        match c {
            '\\' | '_' | '*' if !quote => skip = true,
            '"' => quote = !quote,
            ';' if !quote => {
                out.push(&code[start..i]);
                start = i + 1;
            }
            _ => {}
        }
    }
    out.push(&code[start..]);
    out
}

fn color_hex(name: &str) -> Option<&'static str> {
    Some(match name.to_ascii_lowercase().as_str() {
        "black" => "#000000",
        "blue" => "#0000ff",
        "cyan" => "#00ffff",
        "green" => "#00ff00",
        "magenta" => "#ff00ff",
        "red" => "#ff0000",
        "white" => "#ffffff",
        "yellow" => "#ffff00",
        _ => return None,
    })
}

struct Parsed {
    tokens: Vec<Tok>,
    color: Option<&'static str>,
}

fn tokenize(code: &str, section: &str) -> Result<Parsed> {
    let chars: Vec<char> = section.chars().collect();
    let mut tokens: Vec<Tok> = Vec::new();
    let mut color = None;
    let mut i = 0;
    let push_text = |tokens: &mut Vec<Tok>, s: &str| match tokens.last_mut() {
        Some(Tok::Text(t)) => t.push_str(s),
        _ => tokens.push(Tok::Text(s.to_string())),
    };
    while i < chars.len() {
        let c = chars[i];
        let lower = c.to_ascii_lowercase();
        match c {
            '"' => {
                let mut j = i + 1;
                let mut s = String::new();
                while j < chars.len() && chars[j] != '"' {
                    s.push(chars[j]);
                    j += 1;
                }
                push_text(&mut tokens, &s);
                i = j + 1;
            }
            '\\' => {
                if let Some(n) = chars.get(i + 1) {
                    push_text(&mut tokens, &n.to_string());
                }
                i += 2;
            }
            '_' => {
                push_text(&mut tokens, " ");
                i += 2;
            }
            '*' => i += 2,
            '[' => {
                let mut j = i + 1;
                let mut inner = String::new();
                while j < chars.len() && chars[j] != ']' {
                    inner.push(chars[j]);
                    j += 1;
                }
                i = j + 1;
                let low = inner.to_ascii_lowercase();
                if let Some(hex) = color_hex(&inner) {
                    color = Some(hex);
                } else if !low.is_empty() && low.chars().all(|c| c == 'h') {
                    tokens.push(Tok::Hours { long: low.len() > 1, elapsed: true });
                } else if !low.is_empty() && low.chars().all(|c| c == 'm') {
                    tokens.push(Tok::Minutes { long: low.len() > 1, elapsed: true });
                } else if !low.is_empty() && low.chars().all(|c| c == 's') {
                    tokens.push(Tok::Seconds { long: low.len() > 1, elapsed: true, places: 0 });
                } else if let Some(rest) = inner.strip_prefix('$') {
                    // [$R-409]: the symbol, then a locale.
                    let symbol = rest.split('-').next().unwrap_or("");
                    if !symbol.is_empty() {
                        tokens.push(Tok::Currency(symbol.to_string()));
                    }
                } else {
                    return Err(unsupported(code, &format!("[{inner}]")));
                }
            }
            '0' | '#' | '?' | '.' | ','
                if matches!(c, '0' | '#' | '?') || chars.get(i + 1).is_some_and(|n| matches!(n, '0' | '#' | '?')) =>
            {
                // A run of digit placeholders, with its separators.
                let mut j = i;
                while j < chars.len() && matches!(chars[j], '0' | '#' | '?' | '.' | ',') {
                    j += 1;
                }
                // Commas at the end scale by a thousand each; a lone `.` at the end is text.
                let mut run: Vec<char> = chars[i..j].to_vec();
                let mut factor = 0u32;
                while run.last() == Some(&',') {
                    run.pop();
                    factor += 1;
                }
                let trailing_dot = run.last() == Some(&'.');
                if trailing_dot {
                    run.pop();
                }
                if run.contains(&'?') {
                    return Err(unsupported(code, "a fraction or `?` digit placeholder"));
                }
                let (int_part, frac_part) = match run.iter().position(|&ch| ch == '.') {
                    Some(p) => (&run[..p], &run[p + 1..]),
                    None => (&run[..], &run[run.len()..]),
                };
                let grouping = int_part.contains(&',');
                let min_int = int_part.iter().filter(|&&ch| ch == '0').count();
                let places = frac_part.iter().filter(|&&ch| matches!(ch, '0' | '#')).count();
                i = j;
                // Scientific: 0.00E+00
                if matches!(chars.get(i), Some('E' | 'e')) && matches!(chars.get(i + 1), Some('+' | '-')) {
                    let mut k = i + 2;
                    while chars.get(k) == Some(&'0') {
                        k += 1;
                    }
                    tokens.push(Tok::Sci { min_int: min_int.max(1), places, exp: (k - i - 2).max(1) });
                    i = k;
                } else {
                    tokens.push(Tok::Number { min_int, places, grouping, factor: factor.min(2) });
                }
                if trailing_dot {
                    push_text(&mut tokens, ".");
                }
            }
            '%' => {
                tokens.push(Tok::Percent);
                i += 1;
            }
            '@' => {
                tokens.push(Tok::TextContent);
                i += 1;
            }
            'G' | 'g' if chars[i..].iter().collect::<String>().to_ascii_lowercase().starts_with("general") => {
                tokens.push(Tok::Number { min_int: 0, places: usize::MAX, grouping: false, factor: 0 });
                i += 7;
            }
            'd' | 'D' | 'm' | 'M' | 'y' | 'Y' | 'h' | 'H' | 's' | 'S' => {
                let mut j = i;
                while j < chars.len() && chars[j].to_ascii_lowercase() == lower {
                    j += 1;
                }
                let n = j - i;
                i = j;
                tokens.push(match lower {
                    'd' => Tok::Day(n),
                    'm' => Tok::M(n),
                    'y' => Tok::Year(n),
                    'h' => Tok::Hours { long: n > 1, elapsed: false },
                    _ => {
                        // Fractions of a second: ss.00
                        let mut places = 0;
                        if chars.get(i) == Some(&'.') && chars.get(i + 1) == Some(&'0') {
                            let mut k = i + 1;
                            while chars.get(k) == Some(&'0') {
                                k += 1;
                            }
                            places = k - i - 1;
                            i = k;
                        }
                        Tok::Seconds { long: n > 1, elapsed: false, places }
                    }
                });
            }
            'A' | 'a' => {
                let rest: String = chars[i..].iter().take(5).collect::<String>().to_ascii_uppercase();
                if rest.starts_with("AM/PM") {
                    tokens.push(Tok::AmPm);
                    i += 5;
                } else if rest.starts_with("A/P") {
                    tokens.push(Tok::AmPm);
                    i += 3;
                } else {
                    push_text(&mut tokens, &c.to_string());
                    i += 1;
                }
            }
            '/' if tokens.iter().any(|t| matches!(t, Tok::Number { .. }))
                && !tokens.iter().any(|t| matches!(t, Tok::Day(_) | Tok::M(_) | Tok::Year(_))) =>
            {
                return Err(unsupported(code, "a fraction"));
            }
            _ => {
                push_text(&mut tokens, &c.to_string());
                i += 1;
            }
        }
    }
    // An `m` after an hour or before a second is minutes; any other is a month.
    for k in 0..tokens.len() {
        if let Tok::M(n) = tokens[k] {
            let unit = |t: &Tok| !matches!(t, Tok::Text(_));
            let before = tokens[..k].iter().rev().find(|t| unit(t));
            let after = tokens[k + 1..].iter().find(|t| unit(t));
            let minutes = matches!(before, Some(Tok::Hours { .. })) || matches!(after, Some(Tok::Seconds { .. }));
            tokens[k] = if minutes { Tok::Minutes { long: n > 1, elapsed: false } } else { Tok::Month(n) };
        }
    }
    Ok(Parsed { tokens, color })
}

fn escape_text(s: &str) -> String {
    crate::escape::escape(s)
}

fn element_xml(tok: &Tok, out: &mut String) {
    use std::fmt::Write;
    let style = |long: bool| if long { " number:style=\"long\"" } else { "" };
    match tok {
        Tok::Text(t) => {
            let _ = write!(out, "<number:text>{}</number:text>", escape_text(t));
        }
        Tok::Number { places: usize::MAX, .. } => out.push_str("<number:number/>"),
        Tok::Number { min_int, places, grouping, factor } => {
            let _ = write!(
                out,
                "<number:number number:decimal-places=\"{places}\" number:min-decimal-places=\"{places}\" number:min-integer-digits=\"{min_int}\""
            );
            if *grouping {
                out.push_str(" number:grouping=\"true\"");
            }
            if *factor > 0 {
                let _ = write!(out, " number:display-factor=\"{}\"", 1000u64.pow(*factor));
            }
            out.push_str("/>");
        }
        Tok::Sci { min_int, places, exp } => {
            let _ = write!(
                out,
                "<number:scientific-number number:decimal-places=\"{places}\" number:min-integer-digits=\"{min_int}\" number:min-exponent-digits=\"{exp}\"/>"
            );
        }
        Tok::Percent => out.push_str("<number:text>%</number:text>"),
        Tok::Currency(s) => {
            let _ = write!(out, "<number:currency-symbol>{}</number:currency-symbol>", escape_text(s));
        }
        Tok::Day(n) => {
            let _ = match n {
                1 | 2 => write!(out, "<number:day{}/>", style(*n == 2)),
                _ => write!(out, "<number:day-of-week{}/>", style(*n >= 4)),
            };
        }
        Tok::Month(n) => {
            let _ =
                write!(out, "<number:month{}{}/>", style(matches!(n, 2 | 4 | 5)), if *n >= 3 { " number:textual=\"true\"" } else { "" });
        }
        Tok::Year(n) => {
            let _ = write!(out, "<number:year{}/>", style(*n != 2 && *n != 1));
        }
        Tok::Hours { long, .. } => {
            let _ = write!(out, "<number:hours{}/>", style(*long));
        }
        Tok::Minutes { long, .. } => {
            let _ = write!(out, "<number:minutes{}/>", style(*long));
        }
        Tok::Seconds { long, places, .. } => {
            let _ = write!(out, "<number:seconds{}", style(*long));
            if *places > 0 {
                let _ = write!(out, " number:decimal-places=\"{places}\"");
            }
            out.push_str("/>");
        }
        Tok::AmPm => out.push_str("<number:am-pm/>"),
        Tok::TextContent => out.push_str("<number:text-content/>"),
        Tok::M(_) => {}
    }
}

/// What kind of style the tokens make, and its element name.
fn classify(tokens: &[Tok]) -> (Kind, &'static str) {
    let any = |f: fn(&Tok) -> bool| tokens.iter().any(f);
    if any(|t| matches!(t, Tok::Day(_) | Tok::Month(_) | Tok::Year(_))) {
        (Kind::Date, "date-style")
    } else if any(|t| matches!(t, Tok::Hours { .. } | Tok::Minutes { .. } | Tok::Seconds { .. } | Tok::AmPm)) {
        (Kind::Time, "time-style")
    } else if any(|t| matches!(t, Tok::TextContent)) {
        (Kind::Text, "text-style")
    } else if any(|t| matches!(t, Tok::Percent)) {
        (Kind::Percent, "percentage-style")
    } else if any(|t| matches!(t, Tok::Currency(_))) {
        (Kind::Number, "currency-style")
    } else {
        (Kind::Number, "number-style")
    }
}

fn style_xml(name: &str, parsed: &Parsed, extra: &str) -> (String, Kind) {
    let (kind, element) = classify(&parsed.tokens);
    let mut xml = format!("<number:{element} style:name=\"{name}\"");
    let elapsed_time = parsed
        .tokens
        .iter()
        .any(|t| matches!(t, Tok::Hours { elapsed: true, .. } | Tok::Minutes { elapsed: true, .. } | Tok::Seconds { elapsed: true, .. }));
    if element == "time-style" && elapsed_time {
        xml.push_str(" number:truncate-on-overflow=\"false\"");
    }
    xml.push('>');
    if let Some(color) = parsed.color {
        xml.push_str(&format!("<style:text-properties fo:color=\"{color}\"/>"));
    }
    for tok in &parsed.tokens {
        element_xml(tok, &mut xml);
    }
    xml.push_str(extra);
    xml.push_str(&format!("</number:{element}>"));
    (xml, kind)
}

/// Converts an Excel number format code to ODS data style XML named `name`. `General` gives `None`.
///
/// One or two sections are supported (the second styles negative numbers, which an ODS does with a
/// `style:map` to a style for the positive ones, named `{name}P0`). Anything with a zero section, a
/// condition, a fraction or a digit placeholder `?` is [`Error::Unsupported`].
pub(crate) fn to_data_style(code: &str, name: &str) -> Result<Option<DataStyle>> {
    if code.eq_ignore_ascii_case("general") {
        return Ok(None);
    }
    let parts = sections(code);
    if parts.len() > 2 {
        return Err(unsupported(code, "more than two sections"));
    }
    let first = tokenize(code, parts[0])?;
    if parts.len() == 1 {
        let (xml, kind) = style_xml(name, &first, "");
        return Ok(Some(DataStyle { xml, kind }));
    }
    let negative = tokenize(code, parts[1])?;
    let positive_name = format!("{name}P0");
    let (positive_xml, kind) = style_xml(&positive_name, &first, "");
    let map = format!("<style:map style:condition=\"value()&gt;=0\" style:apply-style-name=\"{positive_name}\"/>");
    let (negative_xml, _) = style_xml(name, &negative, &map);
    Ok(Some(DataStyle { xml: format!("{positive_xml}{negative_xml}"), kind }))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn kind_of(code: &str) -> Kind {
        to_data_style(code, "N1").unwrap().unwrap().kind
    }

    #[test]
    fn kinds() {
        assert_eq!(kind_of("0.00%"), Kind::Percent);
        assert_eq!(kind_of("yyyy-mm-dd"), Kind::Date);
        assert_eq!(kind_of("dd mmm yyyy hh:mm"), Kind::Date);
        assert_eq!(kind_of("h:mm:ss"), Kind::Time);
        assert_eq!(kind_of("[h]:mm"), Kind::Time);
        assert_eq!(kind_of("mm:ss"), Kind::Time);
        assert_eq!(kind_of("#,##0.00"), Kind::Number);
        assert_eq!(kind_of("\"R\" #,##0.00"), Kind::Number);
        assert_eq!(kind_of("@"), Kind::Text);
        assert!(to_data_style("General", "N1").unwrap().is_none());
    }

    #[test]
    fn refuses_what_it_cannot_hold() {
        assert!(to_data_style("# ?/?", "N1").is_err());
        assert!(to_data_style("[>100]0;0", "N1").is_err());
        assert!(to_data_style("0;-0;0", "N1").is_err());
    }

    #[test]
    fn minutes_and_months() {
        let xml = |c: &str| to_data_style(c, "N1").unwrap().unwrap().xml;
        assert!(xml("h:mm").contains("<number:minutes number:style=\"long\"/>"));
        assert!(xml("mm/dd").contains("<number:month number:style=\"long\"/>"));
        assert!(xml("mmm").contains("number:textual=\"true\""));
    }

    #[test]
    fn read_codes() {
        fn code(f: impl FnOnce(&mut Builder)) -> String {
            let mut b = Builder::new(false);
            f(&mut b);
            b.finish()
        }
        let number = |attrs: &'static str| {
            let xml = format!("<number:number {attrs}/>");
            let mut r = crate::xml::Reader::new(Box::leak(xml.into_bytes().into_boxed_slice()));
            match r.next() {
                crate::xml::Event::Empty(t) => t,
                _ => unreachable!(),
            }
        };
        let t = number("number:decimal-places=\"2\" number:min-integer-digits=\"1\" number:grouping=\"true\"");
        assert_eq!(code(|b| b.element(b"number", &t)), "#,##0.00");
        let t = number("number:decimal-places=\"1\" number:min-integer-digits=\"1\"");
        assert_eq!(
            code(|b| {
                b.element(b"number", &t);
                b.text("%");
            }),
            "0.0%"
        );
    }
}
