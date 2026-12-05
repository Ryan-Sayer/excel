//! Formulas as people type them versus as the file stores them.
//!
//! Excel shows `=XLOOKUP([@Broker],…)`, `=A6#` and `=GROUPBY(…,SUM,…)`, but the file must hold
//! `_xlfn.XLOOKUP(Table[[#This Row],[Broker]],…)`, `_xlfn.ANCHORARRAY(A6)` and `_xleta.SUM`, or Excel
//! refuses to open it. [`to_file`] does that translation; [`to_display`] undoes it. [`shift`] moves
//! relative references, which reading shared formulas needs.
//!
//! You rarely call these yourself. The writer and the [`Editor`](crate::Editor) run [`to_file`] on
//! every formula you give them, and the reader gives you formulas in the stored form for you to turn
//! back with [`to_display`]. They are public so you can see exactly what will be stored, or translate
//! formulas yourself.
//!
//! None of them parse a formula into a tree or check that it is correct. They split the text into
//! pieces (strings, quoted sheet names, `[...]` references, names, numbers and punctuation) and rewrite
//! the pieces they know, so text inside quotes is never touched.
//!
//! ```
//! use excel::formula::{shift, to_display, to_file};
//!
//! let stored = to_file("=TEXTJOIN(\", \",TRUE,A1:A3)", None);
//! assert_eq!(stored.text, "_xlfn.TEXTJOIN(\", \",TRUE,A1:A3)");
//! assert_eq!(to_display(&stored.text), "=TEXTJOIN(\", \",TRUE,A1:A3)");
//!
//! // What a shared formula's neighbour looks like, one row down:
//! assert_eq!(shift("B2*$C$1", 1, 0), "B3*$C$1");
//! ```

/// A piece of a formula.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Kind {
    /// `"text"`
    Str,
    /// `'Sheet name'`
    Quoted,
    /// `[...]`, a structured reference, nested brackets included.
    Bracket,
    /// Names, functions, cell references, `TRUE`.
    Ident,
    Number,
    /// `#N/A`, `#REF!` and the like.
    Error,
    /// The `#` of a spill reference (`A6#`).
    Spill,
    Space,
    /// Any other single character: operators, parentheses, commas.
    Punct,
}

#[derive(Debug, Clone)]
struct Token {
    kind: Kind,
    text: String,
}

fn is_ident_char(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '$' | '\\' | '?')
}

fn lex(formula: &str) -> Vec<Token> {
    let chars: Vec<char> = formula.chars().collect();
    let mut tokens: Vec<Token> = Vec::new();
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        let start = i;
        let kind = match c {
            '"' | '\'' => {
                i += 1;
                while i < chars.len() {
                    if chars[i] == c {
                        if chars.get(i + 1) == Some(&c) {
                            i += 2;
                            continue;
                        }
                        i += 1;
                        break;
                    }
                    i += 1;
                }
                if c == '"' { Kind::Str } else { Kind::Quoted }
            }
            '[' => {
                let mut depth = 0;
                while i < chars.len() {
                    match chars[i] {
                        '\'' => i += 1, // escapes the next character inside a structured reference
                        '[' => depth += 1,
                        ']' => {
                            depth -= 1;
                            if depth == 0 {
                                i += 1;
                                break;
                            }
                        }
                        _ => {}
                    }
                    i += 1;
                }
                Kind::Bracket
            }
            '#' => {
                let after_ref =
                    tokens.last().is_some_and(|t| matches!(t.kind, Kind::Ident | Kind::Bracket | Kind::Quoted) || t.text == ")");
                i += 1;
                if after_ref {
                    Kind::Spill
                } else {
                    while i < chars.len() && (chars[i].is_alphanumeric() || matches!(chars[i], '/' | '!' | '?' | '_')) {
                        i += 1;
                    }
                    Kind::Error
                }
            }
            c if c.is_ascii_digit() || (c == '.' && chars.get(i + 1).is_some_and(char::is_ascii_digit)) => {
                while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == '.') {
                    i += 1;
                }
                if i < chars.len() && (chars[i] == 'E' || chars[i] == 'e') {
                    let mut j = i + 1;
                    if j < chars.len() && (chars[j] == '+' || chars[j] == '-') {
                        j += 1;
                    }
                    if j < chars.len() && chars[j].is_ascii_digit() {
                        i = j;
                        while i < chars.len() && chars[i].is_ascii_digit() {
                            i += 1;
                        }
                    }
                }
                // A name may start with digits only as part of a reference such as 1:1, which the
                // number token already covers; letters straight after digits make an identifier.
                if i < chars.len() && is_ident_char(chars[i]) && !matches!(chars[i], '.') {
                    while i < chars.len() && is_ident_char(chars[i]) {
                        i += 1;
                    }
                    Kind::Ident
                } else {
                    Kind::Number
                }
            }
            c if c.is_whitespace() => {
                while i < chars.len() && chars[i].is_whitespace() {
                    i += 1;
                }
                Kind::Space
            }
            c if is_ident_char(c) => {
                while i < chars.len() && is_ident_char(chars[i]) {
                    i += 1;
                }
                Kind::Ident
            }
            _ => {
                i += 1;
                Kind::Punct
            }
        };
        // An escape or quote at the very end can step past the last character.
        i = i.min(chars.len());
        tokens.push(Token { kind, text: chars[start..i].iter().collect() });
    }
    tokens
}

fn join(tokens: &[Token]) -> String {
    tokens.iter().map(|t| t.text.as_str()).collect()
}

/// Functions Excel added after 2007, which the file stores with a `_xlfn.` prefix. The flag marks the
/// ones that return arrays, whose cells are written as dynamic arrays; the second flag marks those
/// stored as `_xlfn._xlws.`.
const FUTURE: &[(&str, bool, bool)] = &[
    ("ACOT", false, false),
    ("ACOTH", false, false),
    ("AGGREGATE", false, false),
    ("ANCHORARRAY", true, false),
    ("ARABIC", false, false),
    ("ARRAYTOTEXT", false, false),
    ("BASE", false, false),
    ("BETA.DIST", false, false),
    ("BETA.INV", false, false),
    ("BINOM.DIST", false, false),
    ("BINOM.DIST.RANGE", false, false),
    ("BINOM.INV", false, false),
    ("BITAND", false, false),
    ("BITLSHIFT", false, false),
    ("BITOR", false, false),
    ("BITRSHIFT", false, false),
    ("BITXOR", false, false),
    ("BYCOL", true, false),
    ("BYROW", true, false),
    ("CEILING.MATH", false, false),
    ("CEILING.PRECISE", false, false),
    ("CHISQ.DIST", false, false),
    ("CHISQ.DIST.RT", false, false),
    ("CHISQ.INV", false, false),
    ("CHISQ.INV.RT", false, false),
    ("CHISQ.TEST", false, false),
    ("CHOOSECOLS", true, false),
    ("CHOOSEROWS", true, false),
    ("COMBINA", false, false),
    ("CONCAT", false, false),
    ("CONFIDENCE.NORM", false, false),
    ("CONFIDENCE.T", false, false),
    ("COT", false, false),
    ("COTH", false, false),
    ("COVARIANCE.P", false, false),
    ("COVARIANCE.S", false, false),
    ("CSC", false, false),
    ("CSCH", false, false),
    ("DAYS", false, false),
    ("DECIMAL", false, false),
    ("DROP", true, false),
    ("ENCODEURL", false, false),
    ("ERF.PRECISE", false, false),
    ("ERFC.PRECISE", false, false),
    ("EXPAND", true, false),
    ("EXPON.DIST", false, false),
    ("F.DIST", false, false),
    ("F.DIST.RT", false, false),
    ("F.INV", false, false),
    ("F.INV.RT", false, false),
    ("F.TEST", false, false),
    ("FIELDVALUE", false, false),
    ("FILTER", true, true),
    ("FILTERXML", false, false),
    ("FLOOR.MATH", false, false),
    ("FLOOR.PRECISE", false, false),
    ("FORECAST.ETS", false, false),
    ("FORECAST.ETS.CONFINT", false, false),
    ("FORECAST.ETS.SEASONALITY", false, false),
    ("FORECAST.ETS.STAT", false, false),
    ("FORECAST.LINEAR", false, false),
    ("FORMULATEXT", false, false),
    ("GAMMA", false, false),
    ("GAMMA.DIST", false, false),
    ("GAMMA.INV", false, false),
    ("GAMMALN.PRECISE", false, false),
    ("GAUSS", false, false),
    ("GROUPBY", true, false),
    ("HSTACK", true, false),
    ("HYPGEOM.DIST", false, false),
    ("IFNA", false, false),
    ("IFS", false, false),
    ("IMAGE", false, false),
    ("IMCOSH", false, false),
    ("IMCOT", false, false),
    ("IMCSC", false, false),
    ("IMCSCH", false, false),
    ("IMSEC", false, false),
    ("IMSECH", false, false),
    ("IMSINH", false, false),
    ("IMTAN", false, false),
    ("ISFORMULA", false, false),
    ("ISOMITTED", false, false),
    ("ISOWEEKNUM", false, false),
    ("LAMBDA", true, false),
    ("LET", false, false),
    ("LOGNORM.DIST", false, false),
    ("LOGNORM.INV", false, false),
    ("MAKEARRAY", true, false),
    ("MAP", true, false),
    ("MAXIFS", false, false),
    ("MINIFS", false, false),
    ("MODE.MULT", false, false),
    ("MODE.SNGL", false, false),
    ("MUNIT", false, false),
    ("NEGBINOM.DIST", false, false),
    ("NORM.DIST", false, false),
    ("NORM.INV", false, false),
    ("NORM.S.DIST", false, false),
    ("NORM.S.INV", false, false),
    ("NUMBERVALUE", false, false),
    ("PDURATION", false, false),
    ("PERCENTILE.EXC", false, false),
    ("PERCENTILE.INC", false, false),
    ("PERCENTOF", false, false),
    ("PERCENTRANK.EXC", false, false),
    ("PERCENTRANK.INC", false, false),
    ("PERMUTATIONA", false, false),
    ("PHI", false, false),
    ("PIVOTBY", true, false),
    ("POISSON.DIST", false, false),
    ("PQSOURCE", false, false),
    ("PYTHON", false, false),
    ("QUARTILE.EXC", false, false),
    ("QUARTILE.INC", false, false),
    ("QUERYSTRING", false, false),
    ("RANDARRAY", true, false),
    ("RANK.AVG", false, false),
    ("RANK.EQ", false, false),
    ("REDUCE", true, false),
    ("REGEXEXTRACT", true, false),
    ("REGEXREPLACE", false, false),
    ("REGEXTEST", false, false),
    ("RRI", false, false),
    ("SCAN", true, false),
    ("SEC", false, false),
    ("SECH", false, false),
    ("SEQUENCE", true, false),
    ("SHEET", false, false),
    ("SHEETS", false, false),
    ("SINGLE", true, false),
    ("SKEW.P", false, false),
    ("SORT", true, true),
    ("SORTBY", true, false),
    ("STDEV.P", false, false),
    ("STDEV.S", false, false),
    ("SWITCH", true, false),
    ("T.DIST", false, false),
    ("T.DIST.2T", false, false),
    ("T.DIST.RT", false, false),
    ("T.INV", false, false),
    ("T.INV.2T", false, false),
    ("T.TEST", false, false),
    ("TAKE", true, false),
    ("TEXTAFTER", false, false),
    ("TEXTBEFORE", false, false),
    ("TEXTJOIN", false, false),
    ("TEXTSPLIT", true, false),
    ("TOCOL", true, false),
    ("TOROW", true, false),
    ("TRIMRANGE", true, false),
    ("UNICHAR", false, false),
    ("UNICODE", false, false),
    ("UNIQUE", true, false),
    ("VALUETOTEXT", false, false),
    ("VAR.P", false, false),
    ("VAR.S", false, false),
    ("VSTACK", true, false),
    ("WEBSERVICE", false, false),
    ("WEIBULL.DIST", false, false),
    ("WRAPCOLS", true, false),
    ("WRAPROWS", true, false),
    ("XLOOKUP", true, false),
    ("XMATCH", true, false),
    ("XOR", false, false),
    ("Z.TEST", false, false),
];

fn future(name: &str) -> Option<(bool, bool)> {
    FUTURE.binary_search_by(|(n, _, _)| (*n).cmp(name)).ok().map(|i| (FUTURE[i].1, FUTURE[i].2))
}

/// True for a function a file stores with the `_xlfn.` prefix (one newer than Excel 2007).
pub(crate) fn is_future_function(name: &str) -> bool {
    future(&name.to_ascii_uppercase()).is_some()
}

/// Functions that take a function as an argument; a bare function name there is stored `_xleta.`.
const TAKES_FUNCTION: &[&str] = &["BYCOL", "BYROW", "GROUPBY", "MAKEARRAY", "MAP", "PIVOTBY", "REDUCE", "SCAN"];

/// Functions that can be passed by name (eta-reduced lambdas).
const ETA: &[&str] = &[
    "ARRAYTOTEXT",
    "AVERAGE",
    "AVERAGEA",
    "CONCAT",
    "COUNT",
    "COUNTA",
    "MAX",
    "MEDIAN",
    "MIN",
    "MODE.SNGL",
    "PERCENTOF",
    "PRODUCT",
    "STDEV.P",
    "STDEV.S",
    "SUM",
    "VAR.P",
    "VAR.S",
];

/// The function name without any stored prefixes, upper-cased.
fn bare(name: &str) -> String {
    let mut n = name;
    for p in ["_xlfn.", "_xlws.", "_xleta.", "_xlpm."] {
        loop {
            match n.get(..p.len()) {
                Some(head) if head.eq_ignore_ascii_case(p) => n = &n[p.len()..],
                _ => break,
            }
        }
    }
    n.to_ascii_uppercase()
}

fn next_solid(tokens: &[Token], from: usize) -> Option<usize> {
    (from..tokens.len()).find(|&j| tokens[j].kind != Kind::Space)
}

fn prev_solid(tokens: &[Token], before: usize) -> Option<usize> {
    (0..before).rev().find(|&j| tokens[j].kind != Kind::Space)
}

/// A formula translated for the file, and whether its cell must be a dynamic array. Made by [`to_file`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Translated {
    /// The formula as stored, without the leading `=`.
    pub text: String,
    /// True when the formula uses a function that returns an array (XLOOKUP, FILTER, …), so Excel
    /// expects a dynamic-array cell; otherwise it shows the formula with an `@` in front.
    pub dynamic: bool,
}

/// Translates a formula as typed in Excel into the form the file stores.
///
/// - The leading `=` is dropped.
/// - Functions Excel added after 2007 get their `_xlfn.` prefix (and `_xlfn._xlws.` for `FILTER`,
///   `SORT` and the like), in any case you typed them.
/// - `[@Column]` and `Table[@Column]` become `Table[[#This Row],[Column]]`. `table` is the name of the
///   table the cell sits in, used for the plain `[@Column]` form; pass `None` outside a table.
/// - A spill reference `A6#` becomes `_xlfn.ANCHORARRAY(A6)`.
/// - A function passed by name (`SUM` in `GROUPBY(A:A,B:B,SUM)`) becomes `_xleta.SUM`, and `LET` and
///   `LAMBDA` parameters get `_xlpm.`.
/// - Text inside quotes, and a formula already in the stored form, are left alone.
///
/// The result's [`dynamic`](Translated::dynamic) flag says whether the formula uses a function that
/// returns an array, so its cell must be a dynamic array.
///
/// ```
/// let t = excel::formula::to_file("=XLOOKUP([@Broker],Splits[Broker],Splits[Rate])", Some("Data"));
/// assert_eq!(t.text, "_xlfn.XLOOKUP(Data[[#This Row],[Broker]],Splits[Broker],Splits[Rate])");
/// assert!(t.dynamic);
/// assert_eq!(excel::formula::to_file("=SUM(A6#)", None).text, "SUM(_xlfn.ANCHORARRAY(A6))");
/// ```
pub fn to_file(formula: &str, table: Option<&str>) -> Translated {
    let formula = formula.trim_start();
    let formula = formula.strip_prefix('=').unwrap_or(formula);
    let mut tokens = lex(formula);

    // [@Column] → Table[[#This Row],[Column]]
    let mut i = 0;
    while i < tokens.len() {
        if tokens[i].kind == Kind::Bracket && tokens[i].text.starts_with("[@") {
            // A formula cut off after `[@` has no closing bracket to drop.
            let inner = &tokens[i].text[2..];
            let inner = inner.strip_suffix(']').unwrap_or(inner);
            let spelled = if inner.is_empty() {
                "[#This Row]".to_string()
            } else if inner.starts_with('[') {
                format!("[[#This Row],{inner}]")
            } else {
                format!("[[#This Row],[{inner}]]")
            };
            let has_table = i > 0 && tokens[i - 1].kind == Kind::Ident;
            tokens[i].text = match (has_table, table) {
                (false, Some(t)) => format!("{t}{spelled}"),
                _ => spelled,
            };
        }
        i += 1;
    }

    // A6# → _xlfn.ANCHORARRAY(A6)
    let mut i = 0;
    while i < tokens.len() {
        if tokens[i].kind == Kind::Spill && i > 0 {
            let mut start = i - 1;
            if start >= 2 && tokens[start - 1].text == "!" && matches!(tokens[start - 2].kind, Kind::Ident | Kind::Quoted) {
                start -= 2;
            }
            let reference = join(&tokens[start..i]);
            let replacement = Token { kind: Kind::Ident, text: format!("_xlfn.ANCHORARRAY({reference})") };
            tokens.splice(start..=i, [replacement]);
            i = start + 1;
            continue;
        }
        i += 1;
    }
    // ANCHORARRAY(...) produced above is one token; lex again so the passes below see its pieces.
    let mut tokens = lex(&join(&tokens));

    // Function prefixes, LET/LAMBDA parameters and eta-reduced function arguments.
    let mut dynamic = false;
    let mut stack: Vec<(String, usize)> = Vec::new(); // (function, argument index)
    let mut params: Vec<String> = Vec::new();
    // First pass: find LET and LAMBDA parameter names.
    for (j, t) in tokens.iter().enumerate() {
        match t.kind {
            Kind::Ident if tokens.get(j + 1).is_some_and(|n| n.text == "(") => {}
            Kind::Ident => {
                if let Some((f, arg)) = stack.last() {
                    let is_param = match f.as_str() {
                        "LET" => arg % 2 == 0 && next_solid(&tokens, j + 1).is_some_and(|n| tokens[n].text == ","),
                        "LAMBDA" => next_solid(&tokens, j + 1).is_some_and(|n| tokens[n].text == ","),
                        _ => false,
                    };
                    let only_thing = prev_solid(&tokens, j).is_some_and(|p| tokens[p].text == "(" || tokens[p].text == ",");
                    if is_param && only_thing {
                        params.push(bare(&t.text));
                    }
                }
            }
            Kind::Punct if t.text == "(" => {
                let f = j.checked_sub(1).filter(|&p| tokens[p].kind == Kind::Ident).map(|p| bare(&tokens[p].text)).unwrap_or_default();
                stack.push((f, 0));
            }
            Kind::Punct if t.text == ")" => {
                stack.pop();
            }
            Kind::Punct if t.text == "," => {
                if let Some(top) = stack.last_mut() {
                    top.1 += 1;
                }
            }
            _ => {}
        }
    }
    stack.clear();
    for j in 0..tokens.len() {
        let kind = tokens[j].kind;
        let is_call = kind == Kind::Ident && tokens.get(j + 1).is_some_and(|n| n.text == "(");
        if is_call {
            let name = bare(&tokens[j].text);
            if let Some((dyn_fn, xlws)) = future(&name) {
                dynamic |= dyn_fn;
                if !tokens[j].text.contains('.') || !tokens[j].text.to_ascii_lowercase().starts_with("_xl") {
                    let prefix = if xlws { "_xlfn._xlws." } else { "_xlfn." };
                    tokens[j].text = format!("{prefix}{name}");
                }
            }
        } else if kind == Kind::Ident {
            let name = bare(&tokens[j].text);
            let already = tokens[j].text.starts_with("_xl");
            let after_dot_or_sheet = j > 0 && (tokens[j - 1].text == "!" || tokens[j - 1].kind == Kind::Bracket);
            if !already && !after_dot_or_sheet {
                if params.contains(&name) {
                    tokens[j].text = format!("_xlpm.{}", tokens[j].text);
                } else if ETA.contains(&name.as_str())
                    && stack.last().is_some_and(|(f, _)| TAKES_FUNCTION.contains(&f.as_str()))
                    && prev_solid(&tokens, j).is_some_and(|p| tokens[p].text == "(" || tokens[p].text == ",")
                    && next_solid(&tokens, j + 1).is_some_and(|n| tokens[n].text == "," || tokens[n].text == ")")
                {
                    tokens[j].text = format!("_xleta.{}", tokens[j].text);
                }
            }
        } else if kind == Kind::Punct && tokens[j].text == "(" {
            let f = j.checked_sub(1).filter(|&p| tokens[p].kind == Kind::Ident).map(|p| bare(&tokens[p].text)).unwrap_or_default();
            stack.push((f, 0));
        } else if kind == Kind::Punct && tokens[j].text == ")" {
            stack.pop();
        }
    }
    Translated { text: join(&tokens), dynamic }
}

/// Undoes [`to_file`]'s prefixes, for showing a stored formula the way Excel shows it, with a leading
/// `=`: `_xlfn.` and `_xlws.` prefixes are removed, and `ANCHORARRAY(A6)` becomes `A6#`.
///
/// Table references stay in their long form (`Sales[[#This Row],[Amount]]`, not `[@Amount]`). It works
/// on the text and does not know about quotes, so a stored formula with `_xlfn.` inside a string
/// literal loses it there too.
///
/// ```
/// assert_eq!(excel::formula::to_display("_xlfn.SUM(_xlfn.ANCHORARRAY(A6))"), "=SUM(A6#)");
/// ```
pub fn to_display(stored: &str) -> String {
    let mut text = stored.to_string();
    // ANCHORARRAY(ref) back to ref#
    while let Some(at) = text.find("_xlfn.ANCHORARRAY(") {
        let open = at + "_xlfn.ANCHORARRAY(".len();
        let Some(close) = text[open..].find(')') else { break };
        let inner = text[open..open + close].to_string();
        text.replace_range(at..open + close + 1, &format!("{inner}#"));
    }
    for p in ["_xlfn._xlws.", "_xlfn.", "_xleta.", "_xlpm."] {
        text = text.replace(p, "");
    }
    format!("={text}")
}

/// A cell reference token split into its parts.
struct Ref {
    col_abs: bool,
    col: Option<u32>,
    row_abs: bool,
    row: Option<u32>,
}

fn parse_ref(text: &str) -> Option<Ref> {
    let b = text.as_bytes();
    let mut i = 0;
    let col_abs = b.first() == Some(&b'$');
    if col_abs {
        i += 1;
    }
    let ls = i;
    while i < b.len() && b[i].is_ascii_alphabetic() {
        i += 1;
    }
    let letters = &text[ls..i];
    let row_abs = b.get(i) == Some(&b'$');
    if row_abs {
        i += 1;
    }
    let digits = &text[i..];
    if letters.len() > 3 || !digits.bytes().all(|c| c.is_ascii_digit()) {
        return None;
    }
    if letters.is_empty() && digits.is_empty() {
        return None;
    }
    if letters.is_empty() && col_abs {
        // `$5`, a row on its own
        return Some(Ref { col_abs: false, col: None, row_abs: true, row: digits.parse().ok() });
    }
    let col = (!letters.is_empty()).then(|| letters.bytes().fold(0u32, |a, c| a * 26 + (c.to_ascii_uppercase() - b'A' + 1) as u32));
    if col.is_some_and(|c| c > 16_384) {
        return None;
    }
    let row = (!digits.is_empty()).then(|| digits.parse().ok()).flatten();
    if row.is_some_and(|r: u32| r == 0 || r > 1_048_576) {
        return None;
    }
    Some(Ref { col_abs, col, row_abs, row })
}

fn ref_text(r: &Ref) -> String {
    let mut s = String::new();
    if let Some(c) = r.col {
        if r.col_abs {
            s.push('$');
        }
        s.push_str(&crate::cell::col_name((c - 1) as u16));
    }
    if let Some(row) = r.row {
        if r.row_abs {
            s.push('$');
        }
        s.push_str(&row.to_string());
    }
    s
}

/// Which identifier and number tokens are cell, column or row references.
fn reference_positions(tokens: &[Token]) -> Vec<usize> {
    let mut out = Vec::new();
    for (j, t) in tokens.iter().enumerate() {
        if !matches!(t.kind, Kind::Ident | Kind::Number) {
            continue;
        }
        if tokens.get(j + 1).is_some_and(|n| n.text == "(" || n.kind == Kind::Bracket) {
            continue; // a function or a table name
        }
        if j > 0 && tokens[j - 1].kind == Kind::Bracket {
            continue;
        }
        let Some(r) = parse_ref(&t.text) else { continue };
        let beside_colon = (j > 0 && tokens[j - 1].text == ":") || tokens.get(j + 1).is_some_and(|n| n.text == ":");
        let whole = r.col.is_some() && r.row.is_some();
        // A bare column (`A`) or row (`5`) is a reference only as one end of a range like A:A or 1:5.
        if whole || beside_colon {
            if t.kind == Kind::Number && !beside_colon {
                continue;
            }
            out.push(j);
        }
    }
    out
}

/// Moves the relative references in a formula by `rows` and `cols`, as Excel does when a formula is
/// copied (and as shared formulas in the file need). References that would fall off the sheet become
/// `#REF!`. `$`-fixed parts stay put; table references and names are not references to move.
///
/// `formula` is in the stored form, without the leading `=`.
///
/// ```
/// assert_eq!(excel::formula::shift("C2-$B2+SUM(D$1:D2)", 3, 1), "D5-$B5+SUM(E$1:E5)");
/// ```
pub fn shift(formula: &str, rows: i64, cols: i64) -> String {
    if rows == 0 && cols == 0 {
        return formula.to_string();
    }
    let mut tokens = lex(formula);
    for j in reference_positions(&tokens) {
        let Some(mut r) = parse_ref(&tokens[j].text) else { continue };
        let mut broken = false;
        if let (Some(c), false) = (r.col, r.col_abs) {
            let moved = c as i64 + cols;
            broken |= !(1..=16_384).contains(&moved);
            r.col = Some(moved.max(1) as u32);
        }
        if let (Some(row), false) = (r.row, r.row_abs) {
            let moved = row as i64 + rows;
            broken |= !(1..=1_048_576).contains(&moved);
            r.row = Some(moved.max(1) as u32);
        }
        tokens[j].text = if broken { "#REF!".to_string() } else { ref_text(&r) };
    }
    join(&tokens)
}

/// True when the formula has a relative reference, so copying it to another cell changes it.
/// Formulas without one (only `$`-fixed references, table references, names) read the same in every
/// cell, which lets the writer store a whole column of them once.
///
/// ```
/// use excel::formula::has_relative_reference;
/// assert!(has_relative_reference("A1*2"));
/// assert!(!has_relative_reference("$A$1*2"));
/// ```
pub fn has_relative_reference(formula: &str) -> bool {
    let tokens = lex(formula);
    reference_positions(&tokens)
        .into_iter()
        .any(|j| parse_ref(&tokens[j].text).is_some_and(|r| (r.col.is_some() && !r.col_abs) || (r.row.is_some() && !r.row_abs)))
}

/// True when a stored formula may be written once for a whole run of cells (an Excel shared
/// formula): it reads the same in every cell, so no relative references, and it has no table
/// references, which Excel refuses in shared formulas (it will not open such a file).
///
/// ```
/// use excel::formula::can_share;
/// assert!(can_share("$C$8/2"));
/// assert!(!can_share("A1*2")); // relative
/// assert!(!can_share("SUM(Sales[Amount])")); // table reference
/// ```
pub fn can_share(stored: &str) -> bool {
    !has_relative_reference(stored) && !lex(stored).iter().any(|t| t.kind == Kind::Bracket)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn future_list_is_sorted() {
        assert!(FUTURE.windows(2).all(|w| w[0].0 < w[1].0));
    }

    #[test]
    fn translates_newer_functions_and_references() {
        let t = to_file("=PIVOTBY(Ledger[Person],Ledger[Period],Ledger[Amount],SUM,0,0,1,0,1,(Ledger[Period]>=EDATE($B$3,-11)))", None);
        assert_eq!(
            t.text,
            "_xlfn.PIVOTBY(Ledger[Person],Ledger[Period],Ledger[Amount],_xleta.SUM,0,0,1,0,1,(Ledger[Period]>=EDATE($B$3,-11)))"
        );
        assert!(t.dynamic);
        assert_eq!(to_file("=DROP(TAKE(F5#,,1),1)", None).text, "_xlfn.DROP(_xlfn.TAKE(_xlfn.ANCHORARRAY(F5),,1),1)");
        assert_eq!(
            to_file("=IFERROR('My sheet'!B6#/C6#-1,\"\")", None).text,
            "IFERROR(_xlfn.ANCHORARRAY('My sheet'!B6)/_xlfn.ANCHORARRAY(C6)-1,\"\")"
        );
        assert_eq!(to_file("=[@[Amount Ex VAT]]*1.15", Some("Ledger")).text, "Ledger[[#This Row],[Amount Ex VAT]]*1.15");
        assert_eq!(to_file("=T[@Agency]", Some("Ledger")).text, "T[[#This Row],[Agency]]");
        let plain = to_file("=TEXT(B2,\"XLOOKUP(\")&YEAR(A2)", None);
        assert_eq!(plain.text, "TEXT(B2,\"XLOOKUP(\")&YEAR(A2)");
        assert!(!plain.dynamic);
        assert_eq!(to_file("=FILTER(A:A,B:B>0)", None).text, "_xlfn._xlws.FILTER(A:A,B:B>0)");
        // already stored-form text stays as it is
        assert_eq!(to_file("_xlfn.XLOOKUP(1,A:A,B:B)", None).text, "_xlfn.XLOOKUP(1,A:A,B:B)");
        assert_eq!(to_file("=GROUPBY(A2:A9,B2:B9,_xleta.SUM)", None).text, "_xlfn.GROUPBY(A2:A9,B2:B9,_xleta.SUM)");
    }

    #[test]
    fn let_and_lambda_parameters() {
        assert_eq!(to_file("=LET(x,A1*2,y,x+1,x*y)", None).text, "_xlfn.LET(_xlpm.x,A1*2,_xlpm.y,_xlpm.x+1,_xlpm.x*_xlpm.y)");
        assert_eq!(to_file("=MAP(A1:A3,LAMBDA(v,v*2))", None).text, "_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))");
    }

    #[test]
    fn shifting_and_relative_detection() {
        assert_eq!(shift("A1+$A$1+A$1+$A1", 1, 1), "B2+$A$1+B$1+$A2");
        assert_eq!(shift("SUM(A:B)+SUM(2:3)+Sheet2!C3", 2, 1), "SUM(B:C)+SUM(4:5)+Sheet2!D5");
        assert_eq!(shift("A1+LOG10(4)+T[[#This Row],[A1]]", 1, 0), "A2+LOG10(4)+T[[#This Row],[A1]]");
        assert_eq!(shift("A1", -1, 0), "#REF!");
        assert_eq!(shift("\"A1\"&B1", 1, 0), "\"A1\"&B2");
        assert!(!has_relative_reference("Ledger[[#This Row],[Amount]]*1.15"));
        assert!(!has_relative_reference("XLOOKUP($A$1,T[A],T[B])+1.15E+3"));
        assert!(has_relative_reference("C2-B2"));
        assert!(has_relative_reference("SUM(A:A)"));
        assert!(can_share("$A$1*2"));
        assert!(!can_share("T[[#This Row],[x]]*2"));
        assert!(!can_share("SUM(T[x])"));
        assert!(can_share("\"[x]\"&$A$1"));
    }
}
