//! Excel formula text to BIFF8 formula tokens (`rgce`).
//!
//! The text is parsed into a small tree (operators by Excel's precedence, references, calls), each
//! operand is given the class its place asks for (reference, value or array), and the tree is written
//! out in reverse Polish order. Anything that cannot be written exactly is an error, never a guess.

use super::functions::{self, Called, Func};
use crate::error::{Error, Result};

/// Excel 97–2003 stops at 1,024 characters of formula text.
const MAX_TEXT: usize = 1024;
/// ...at 30 arguments to one function...
const MAX_ARGS: usize = 30;
/// ...and at 7 functions inside one another.
const MAX_NESTING: usize = 7;
/// A text constant inside a formula is at most 255 characters.
const MAX_STRING: usize = 255;

pub(super) const LAST_ROW: u32 = 65_535;
pub(super) const LAST_COL: u32 = 255;

/// What `ptgNameX` and `ptgRef3d` point at: one row of the EXTERNSHEET table.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Xti {
    pub supbook: u16,
    pub first: u16,
    pub last: u16,
}

/// What every formula of a workbook shares: the sheets and names it can refer to, and the tables of
/// external references and hidden names the formulas add to.
pub(super) struct Book<'a> {
    pub sheets: Vec<&'a str>,
    /// The names the user defined, in the order of their NAME records, with their sheet if local.
    pub names: Vec<(&'a str, Option<usize>)>,
    /// Hidden `_xlfn.` function names used, in order of first use.
    pub future: Vec<&'static str>,
    /// Add-in functions used, in order of first use.
    pub add_ins: Vec<&'static str>,
    pub xtis: Vec<Xti>,
}

impl<'a> Book<'a> {
    pub fn new(sheets: Vec<&'a str>, names: Vec<(&'a str, Option<usize>)>) -> Self {
        Book { sheets, names, future: Vec::new(), add_ins: Vec::new(), xtis: Vec::new() }
    }

    fn xti(&mut self, x: Xti) -> u16 {
        match self.xtis.iter().position(|e| *e == x) {
            Some(i) => i as u16,
            None => {
                self.xtis.push(x);
                self.xtis.len() as u16 - 1
            }
        }
    }

    fn sheet_xti(&mut self, first: usize, last: usize) -> u16 {
        self.xti(Xti { supbook: 0, first: first as u16, last: last as u16 })
    }

    fn add_in_xti(&mut self) -> u16 {
        self.xti(Xti { supbook: 1, first: 0xFFFE, last: 0xFFFE })
    }

    /// 1-based position among the NAME records of a hidden function name.
    fn future_index(&mut self, name: &'static str) -> u32 {
        let at = match self.future.iter().position(|n| *n == name) {
            Some(i) => i,
            None => {
                self.future.push(name);
                self.future.len() - 1
            }
        };
        (self.names.len() + at + 1) as u32
    }

    fn add_in_index(&mut self, name: &'static str) -> u32 {
        match self.add_ins.iter().position(|n| *n == name) {
            Some(i) => i as u32 + 1,
            None => {
                self.add_ins.push(name);
                self.add_ins.len() as u32
            }
        }
    }
}

/// Where a formula is, for error messages.
pub(super) struct Site<'a> {
    /// The sheet it is on; none for the formula of a name.
    pub sheet: Option<usize>,
    pub cell: Option<(u32, u16)>,
    /// The name it defines, when it is one.
    pub name: &'a str,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Class {
    Ref = 0x20,
    Value = 0x40,
    Array = 0x60,
}

#[derive(Debug, Clone, Copy)]
struct Cell {
    row: u32,
    col: u32,
    row_abs: bool,
    col_abs: bool,
}

#[derive(Debug)]
enum Node {
    Num(f64),
    Str(Vec<u16>),
    Bool(bool),
    Err(u8),
    Missing,
    Ref { ixti: Option<u16>, at: Cell },
    Area { ixti: Option<u16>, from: Cell, to: Cell },
    Name(u32),
    Call { f: Func, args: Vec<Node> },
    Future { name: u32, params: &'static str, args: Vec<Node> },
    AddIn { xti: u16, name: u32, args: Vec<Node> },
    Unary(u8, Box<Node>),
    Percent(Box<Node>),
    Paren(Box<Node>),
    Binary(u8, Box<Node>, Box<Node>),
}

const ADD: u8 = 0x03;
const SUB: u8 = 0x04;
const MUL: u8 = 0x05;
const DIV: u8 = 0x06;
const POW: u8 = 0x07;
const CONCAT: u8 = 0x08;
const LT: u8 = 0x09;
const LE: u8 = 0x0A;
const EQ: u8 = 0x0B;
const GE: u8 = 0x0C;
const GT: u8 = 0x0D;
const NE: u8 = 0x0E;
const ISECT: u8 = 0x0F;
const UNION: u8 = 0x10;
const RANGE: u8 = 0x11;
const UPLUS: u8 = 0x12;
const UMINUS: u8 = 0x13;

/// Compiles `text` (with or without the leading `=`). `two_d` says whether references without a sheet
/// are allowed; a defined name must name its sheet.
pub(super) fn compile(book: &mut Book<'_>, text: &str, site: &Site<'_>, two_d: bool) -> Result<Vec<u8>> {
    let mut p = Parser { s: text.chars().collect(), i: 0, book, site, two_d, union_ok: true, depth: 0 };
    p.skip_ws();
    if p.peek() == Some('=') {
        p.i += 1;
    }
    let body_len = p.s.len() - p.i;
    if body_len > MAX_TEXT {
        return Err(p.unsupported(&format!("is {body_len} characters long; Excel 97-2003 allows {MAX_TEXT}")));
    }
    let node = p.expr()?;
    p.skip_ws();
    if let Some(c) = p.peek() {
        return Err(p.invalid(&format!("has {c:?} where an operator was expected")));
    }
    let mut out = Vec::new();
    p.emit(&node, Class::Value, &mut out)?;
    Ok(out)
}

struct Parser<'a, 'b> {
    s: Vec<char>,
    i: usize,
    book: &'b mut Book<'a>,
    site: &'b Site<'b>,
    two_d: bool,
    /// Whether a comma is the union operator here (inside brackets) or ends an argument.
    union_ok: bool,
    depth: usize,
}

fn is_word_char(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '$' | '\\')
}

/// `A1`, `$A$1`, `a1`: zero-based row and column and whether each is absolute.
fn cell_word(w: &str) -> Option<Cell> {
    let b = w.as_bytes();
    let mut i = 0;
    let col_abs = b.first() == Some(&b'$');
    if col_abs {
        i += 1;
    }
    let letters = i;
    while i < b.len() && b[i].is_ascii_alphabetic() {
        i += 1;
    }
    let n = i - letters;
    if n == 0 || n > 3 {
        return None;
    }
    let col = b[letters..i].iter().fold(0u32, |c, l| c * 26 + u32::from(l.to_ascii_uppercase() - b'A' + 1));
    let row_abs = b.get(i) == Some(&b'$');
    if row_abs {
        i += 1;
    }
    let digits = i;
    while i < b.len() && b[i].is_ascii_digit() {
        i += 1;
    }
    if i != b.len() || i == digits || i - digits > 7 {
        return None;
    }
    let row: u32 = w[digits..].parse().ok()?;
    if row == 0 || row > 1_048_576 || col > 16_384 {
        return None;
    }
    Some(Cell { row: row - 1, col: col - 1, row_abs, col_abs })
}

/// `A`, `$AB`: a column on its own, for `A:C`.
fn col_word(w: &str) -> Option<(u32, bool)> {
    let (abs, letters) = match w.strip_prefix('$') {
        Some(rest) => (true, rest),
        None => (false, w),
    };
    if letters.is_empty() || letters.len() > 3 || !letters.bytes().all(|b| b.is_ascii_alphabetic()) {
        return None;
    }
    let col = letters.bytes().fold(0u32, |c, l| c * 26 + u32::from(l.to_ascii_uppercase() - b'A' + 1));
    (col <= 16_384).then_some((col - 1, abs))
}

/// `3`, `$3`: a row on its own, for `1:3`.
fn row_word(w: &str) -> Option<(u32, bool)> {
    let (abs, digits) = match w.strip_prefix('$') {
        Some(rest) => (true, rest),
        None => (false, w),
    };
    if digits.is_empty() || digits.len() > 7 || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let row: u32 = digits.parse().ok()?;
    (1..=1_048_576).contains(&row).then(|| (row - 1, abs))
}

fn error_code(text: &str) -> Option<u8> {
    Some(match text.to_ascii_uppercase().as_str() {
        "#NULL!" => 0x00,
        "#DIV/0!" => 0x07,
        "#VALUE!" => 0x0F,
        "#REF!" => 0x17,
        "#NAME?" => 0x1D,
        "#NUM!" => 0x24,
        "#N/A" => 0x2A,
        _ => return None,
    })
}

impl<'a> Parser<'a, '_> {
    fn where_(&self) -> String {
        match (self.site.sheet, self.site.cell) {
            (Some(s), Some((row, col))) => format!("{}!{}", self.book.sheets[s], crate::cell::cell_name(row, col)),
            _ => format!("the name {:?}", self.site.name),
        }
    }

    fn invalid(&self, what: &str) -> Error {
        Error::Invalid(format!("the formula in {} {what}", self.where_()))
    }

    fn unsupported(&self, what: &str) -> Error {
        Error::Unsupported(format!("the formula in {} {what}", self.where_()))
    }

    fn peek(&self) -> Option<char> {
        self.s.get(self.i).copied()
    }

    fn skip_ws(&mut self) {
        while self.peek().is_some_and(char::is_whitespace) {
            self.i += 1;
        }
    }

    /// Consumes `op` if it comes next (after spaces).
    fn eat(&mut self, op: &str) -> bool {
        self.skip_ws();
        let n = op.chars().count();
        if self.s[self.i..].iter().take(n).copied().eq(op.chars()) {
            self.i += n;
            true
        } else {
            false
        }
    }

    fn word(&mut self) -> String {
        let start = self.i;
        while self.peek().is_some_and(is_word_char) {
            self.i += 1;
        }
        self.s[start..self.i].iter().collect()
    }

    // ---- the grammar, loosest operators first ----

    fn expr(&mut self) -> Result<Node> {
        let mut lhs = self.concat()?;
        loop {
            self.skip_ws();
            let op = if self.eat("<=") {
                LE
            } else if self.eat(">=") {
                GE
            } else if self.eat("<>") {
                NE
            } else if self.eat("<") {
                LT
            } else if self.eat(">") {
                GT
            } else if self.eat("=") {
                EQ
            } else {
                return Ok(lhs);
            };
            let rhs = self.concat()?;
            lhs = Node::Binary(op, Box::new(lhs), Box::new(rhs));
        }
    }

    fn concat(&mut self) -> Result<Node> {
        let mut lhs = self.additive()?;
        while self.eat("&") {
            let rhs = self.additive()?;
            lhs = Node::Binary(CONCAT, Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    fn additive(&mut self) -> Result<Node> {
        let mut lhs = self.multiplicative()?;
        loop {
            let op = if self.eat("+") {
                ADD
            } else if self.eat("-") {
                SUB
            } else {
                return Ok(lhs);
            };
            let rhs = self.multiplicative()?;
            lhs = Node::Binary(op, Box::new(lhs), Box::new(rhs));
        }
    }

    fn multiplicative(&mut self) -> Result<Node> {
        let mut lhs = self.power()?;
        loop {
            let op = if self.eat("*") {
                MUL
            } else if self.eat("/") {
                DIV
            } else {
                return Ok(lhs);
            };
            let rhs = self.power()?;
            lhs = Node::Binary(op, Box::new(lhs), Box::new(rhs));
        }
    }

    fn power(&mut self) -> Result<Node> {
        let mut lhs = self.percent()?;
        while self.eat("^") {
            let rhs = self.percent()?;
            lhs = Node::Binary(POW, Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    fn percent(&mut self) -> Result<Node> {
        let mut base = self.unary()?;
        while self.eat("%") {
            base = Node::Percent(Box::new(base));
        }
        Ok(base)
    }

    fn unary(&mut self) -> Result<Node> {
        if self.eat("-") {
            return Ok(Node::Unary(UMINUS, Box::new(self.unary()?)));
        }
        if self.eat("+") {
            return Ok(Node::Unary(UPLUS, Box::new(self.unary()?)));
        }
        self.union()
    }

    fn union(&mut self) -> Result<Node> {
        let mut lhs = self.intersection()?;
        while self.union_ok && self.eat(",") {
            let rhs = self.intersection()?;
            lhs = Node::Binary(UNION, Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    /// A space between two references is Excel's intersection operator.
    fn intersection(&mut self) -> Result<Node> {
        let mut lhs = self.range()?;
        loop {
            let at = self.i;
            if !self.peek().is_some_and(char::is_whitespace) {
                return Ok(lhs);
            }
            self.skip_ws();
            if self.peek().is_some_and(|c| c.is_alphabetic() || matches!(c, '_' | '$' | '\'' | '(' | '\\')) {
                let rhs = self.range()?;
                lhs = Node::Binary(ISECT, Box::new(lhs), Box::new(rhs));
            } else {
                self.i = at;
                return Ok(lhs);
            }
        }
    }

    fn range(&mut self) -> Result<Node> {
        let mut lhs = self.primary()?;
        if self.peek() == Some('#') {
            return Err(self.unsupported("uses a spill reference (the # after a cell), which Excel 97-2003 does not have"));
        }
        while self.peek() == Some(':') {
            self.i += 1;
            let rhs = self.primary()?;
            lhs = Node::Binary(RANGE, Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    fn primary(&mut self) -> Result<Node> {
        self.skip_ws();
        let Some(c) = self.peek() else {
            return Err(self.invalid("ends where a value was expected"));
        };
        match c {
            '(' => {
                self.i += 1;
                let saved = std::mem::replace(&mut self.union_ok, true);
                let inner = self.expr()?;
                self.union_ok = saved;
                if !self.eat(")") {
                    return Err(self.invalid("has a bracket that is never closed"));
                }
                Ok(Node::Paren(Box::new(inner)))
            }
            '"' => self.string(),
            '#' => {
                let start = self.i;
                self.i += 1;
                while self.peek().is_some_and(|c| c.is_ascii_alphanumeric() || matches!(c, '/' | '!' | '?')) {
                    self.i += 1;
                }
                let text: String = self.s[start..self.i].iter().collect();
                match error_code(&text) {
                    Some(code) => Ok(Node::Err(code)),
                    None => Err(self.invalid(&format!("has {text} which is not an error Excel 97-2003 knows"))),
                }
            }
            '{' => Err(self.unsupported("uses an array constant, which is not written to .xls files")),
            '\'' => {
                let name = self.quoted_sheet()?;
                self.after_sheet(name)
            }
            c if c.is_ascii_digit() || c == '.' => self.number(),
            c if is_word_char(c) => self.word_start(),
            c => Err(self.invalid(&format!("has {c:?} where a value was expected"))),
        }
    }

    fn string(&mut self) -> Result<Node> {
        self.i += 1;
        let mut text = String::new();
        loop {
            match self.peek() {
                None => return Err(self.invalid("has a text value that is never closed")),
                Some('"') if self.s.get(self.i + 1) == Some(&'"') => {
                    text.push('"');
                    self.i += 2;
                }
                Some('"') => {
                    self.i += 1;
                    break;
                }
                Some(c) => {
                    text.push(c);
                    self.i += 1;
                }
            }
        }
        let units: Vec<u16> = text.encode_utf16().collect();
        if units.len() > MAX_STRING {
            return Err(
                self.unsupported(&format!("has text of {} characters; Excel 97-2003 allows {MAX_STRING} in a formula", units.len()))
            );
        }
        Ok(Node::Str(units))
    }

    fn number(&mut self) -> Result<Node> {
        let start = self.i;
        while self.peek().is_some_and(|c| c.is_ascii_digit()) {
            self.i += 1;
        }
        // `1:3` is rows, not a number.
        if self.peek() == Some(':') && self.s.get(self.i + 1).is_some_and(|c| c.is_ascii_digit() || *c == '$') && start != self.i {
            let first: String = self.s[start..self.i].iter().collect();
            return self.row_range(&first, None);
        }
        if self.peek() == Some('.') {
            self.i += 1;
            while self.peek().is_some_and(|c| c.is_ascii_digit()) {
                self.i += 1;
            }
        }
        if matches!(self.peek(), Some('e' | 'E')) {
            let mut j = self.i + 1;
            if matches!(self.s.get(j), Some('+' | '-')) {
                j += 1;
            }
            if self.s.get(j).is_some_and(|c| c.is_ascii_digit()) {
                self.i = j;
                while self.peek().is_some_and(|c| c.is_ascii_digit()) {
                    self.i += 1;
                }
            }
        }
        let text: String = self.s[start..self.i].iter().collect();
        match text.parse::<f64>() {
            Ok(n) if n.is_finite() => Ok(Node::Num(n)),
            _ => Err(self.invalid(&format!("has {text:?}, which is not a number"))),
        }
    }

    /// A word: a function, a sheet, a cell, a column range, TRUE/FALSE, or a name.
    fn word_start(&mut self) -> Result<Node> {
        let w = self.word();
        match self.peek() {
            Some('!') => {
                self.i += 1;
                let sheet = self.sheet_index(&w)?;
                return self.reference_on((sheet, sheet));
            }
            Some('(') if !w.contains('$') => return self.call(&w),
            Some(':') => {
                // `Sheet1:Sheet3!A1`, a column range `A:C`, or just the start of a range.
                let colon = self.i;
                self.i += 1;
                if self.peek() == Some('\'') {
                    // `Sheet1:'My Sheet'!A1`
                    let second = self.quoted_sheet()?;
                    if self.peek() == Some('!') {
                        self.i += 1;
                        let (a, b) = (self.sheet_index(&w)?, self.sheet_index(&second)?);
                        return self.reference_on((a, b));
                    }
                    self.i = colon;
                    return self.plain_word(&w, None);
                }
                let second = self.word();
                if self.peek() == Some('!') && !second.is_empty() {
                    self.i += 1;
                    let (a, b) = (self.sheet_index(&w)?, self.sheet_index(&second)?);
                    return self.reference_on((a, b));
                }
                if let (Some((c0, a0)), Some((c1, a1))) = (col_word(&w), col_word(&second)) {
                    return Ok(self.area(
                        None,
                        Cell { row: 0, col: c0, row_abs: a0, col_abs: a0 },
                        Cell { row: u32::MAX, col: c1, row_abs: a1, col_abs: a1 },
                    ));
                }
                if let (Some((r0, a0)), Some((r1, a1))) = (row_word(&w), row_word(&second)) {
                    return Ok(self.area(
                        None,
                        Cell { row: r0, col: 0, row_abs: a0, col_abs: a0 },
                        Cell { row: r1, col: u32::MAX, row_abs: a1, col_abs: a1 },
                    ));
                }
                self.i = colon;
            }
            _ => {}
        }
        self.plain_word(&w, None)
    }

    /// A reference (or local name) after `Sheet!`.
    fn reference_on(&mut self, sheets: (usize, usize)) -> Result<Node> {
        self.skip_ws();
        let w = self.word();
        if w.is_empty() {
            return Err(self.invalid("has a sheet name with nothing after the `!`"));
        }
        if row_word(&w).is_some() && self.peek() == Some(':') {
            return self.row_range(&w, Some(sheets));
        }
        if self.peek() == Some(':')
            && let Some((c0, a0)) = col_word(&w)
        {
            {
                let colon = self.i;
                self.i += 1;
                let second = self.word();
                if let Some((c1, a1)) = col_word(&second) {
                    return Ok(self.area(
                        Some(sheets),
                        Cell { row: 0, col: c0, row_abs: a0, col_abs: a0 },
                        Cell { row: u32::MAX, col: c1, row_abs: a1, col_abs: a1 },
                    ));
                }
                self.i = colon;
            }
        }
        self.plain_word(&w, Some(sheets))
    }

    fn after_sheet(&mut self, name: String) -> Result<Node> {
        if self.peek() != Some('!') {
            return Err(self.invalid(&format!("has the quoted name {name:?} that is not followed by `!`")));
        }
        self.i += 1;
        // `'Sheet 1:Sheet 3'!A1` quotes the whole run of sheets as one name.
        let whole = self.book.sheets.iter().position(|s| s.eq_ignore_ascii_case(&name));
        let sheets = match (whole, name.split_once(':')) {
            (Some(i), _) => (i, i),
            (None, Some((a, b))) => (self.sheet_index(a)?, self.sheet_index(b)?),
            (None, None) => {
                let i = self.sheet_index(&name)?;
                (i, i)
            }
        };
        self.reference_on(sheets)
    }

    /// A quoted sheet name, its doubled apostrophes undone.
    fn quoted_sheet(&mut self) -> Result<String> {
        self.i += 1;
        let mut name = String::new();
        loop {
            match self.peek() {
                None => return Err(self.invalid("has a quoted sheet name that is never closed")),
                Some('\'') if self.s.get(self.i + 1) == Some(&'\'') => {
                    name.push('\'');
                    self.i += 2;
                }
                Some('\'') => {
                    self.i += 1;
                    return Ok(name);
                }
                Some(c) => {
                    name.push(c);
                    self.i += 1;
                }
            }
        }
    }

    fn sheet_index(&self, name: &str) -> Result<usize> {
        if name.starts_with('[') {
            return Err(self.unsupported("refers to another workbook, which is not written to .xls files"));
        }
        self.book
            .sheets
            .iter()
            .position(|s| s.eq_ignore_ascii_case(name))
            .ok_or_else(|| self.invalid(&format!("refers to the sheet {name:?}, which the workbook does not have")))
    }

    fn row_range(&mut self, first: &str, sheets: Option<(usize, usize)>) -> Result<Node> {
        self.i += 1; // the colon
        let second = self.word();
        match (row_word(first), row_word(&second)) {
            (Some((r0, a0)), Some((r1, a1))) => Ok(self.area(
                sheets,
                Cell { row: r0, col: 0, row_abs: a0, col_abs: a0 },
                Cell { row: r1, col: u32::MAX, row_abs: a1, col_abs: a1 },
            )),
            _ => Err(self.invalid(&format!("has {first}:{second}, which is not a range of rows"))),
        }
    }

    /// Builds a reference node; whole columns and rows are marked by `u32::MAX`.
    fn area(&mut self, sheets: Option<(usize, usize)>, from: Cell, to: Cell) -> Node {
        let ixti = sheets.map(|(a, b)| self.book.sheet_xti(a, b));
        Node::Area { ixti, from, to }
    }

    /// A word that is a cell, a cell range's start, TRUE/FALSE or a name.
    fn plain_word(&mut self, w: &str, sheets: Option<(usize, usize)>) -> Result<Node> {
        if let Some(from) = cell_word(w) {
            if self.peek() == Some(':') {
                let colon = self.i;
                self.i += 1;
                let second = self.word();
                if let Some(to) = cell_word(&second) {
                    return Ok(self.area(sheets, from, to));
                }
                self.i = colon;
            }
            let ixti = sheets.map(|(a, b)| self.book.sheet_xti(a, b));
            return Ok(Node::Ref { ixti, at: from });
        }
        if sheets.is_none() {
            if w.eq_ignore_ascii_case("TRUE") {
                return Ok(Node::Bool(true));
            }
            if w.eq_ignore_ascii_case("FALSE") {
                return Ok(Node::Bool(false));
            }
        }
        if w.contains('$') {
            return Err(self.invalid(&format!("has {w:?}, which is not a reference")));
        }
        if self.peek() == Some('[') {
            return Err(self.unsupported(&format!("uses the table reference {w}[...], and Excel 97-2003 has no tables")));
        }
        // A defined name: local to the sheet it is asked for, else on this sheet, else global.
        let local = sheets.map(|(a, _)| a).or(self.site.sheet);
        let find = |sheet: Option<usize>| self.book.names.iter().position(|(n, s)| n.eq_ignore_ascii_case(w) && *s == sheet);
        let found = local.and_then(|s| find(Some(s))).or_else(|| if sheets.is_none() { find(None) } else { None });
        match found {
            Some(i) => Ok(Node::Name(i as u32 + 1)),
            None => Err(self.invalid(&format!("uses the name {w:?}, which is not defined"))),
        }
    }

    fn call(&mut self, name: &str) -> Result<Node> {
        let bare = name.strip_prefix("_xlfn.").or_else(|| name.strip_prefix("_XLFN.")).unwrap_or(name);
        self.i += 1; // the bracket
        // Say so before reading the arguments: LET's own names would otherwise read as undefined.
        if functions::lookup(bare).is_none() && functions::lookup_called(bare).is_none() {
            return Err(self.unsupported(&format!("uses {}, which Excel 97-2003 does not have", bare.to_ascii_uppercase())));
        }
        if self.depth >= MAX_NESTING {
            return Err(self.unsupported(&format!("nests functions more than {MAX_NESTING} deep, which Excel 97-2003 cannot read")));
        }
        self.depth += 1;
        let saved = std::mem::replace(&mut self.union_ok, false);
        let mut args: Vec<Node> = Vec::new();
        self.skip_ws();
        if self.peek() == Some(')') {
            self.i += 1;
        } else {
            loop {
                self.skip_ws();
                // An empty argument.
                if matches!(self.peek(), Some(',' | ')')) {
                    args.push(Node::Missing);
                } else {
                    args.push(self.expr()?);
                }
                self.skip_ws();
                match self.peek() {
                    Some(',') => self.i += 1,
                    Some(')') => {
                        self.i += 1;
                        break;
                    }
                    _ => return Err(self.invalid(&format!("has the call to {name} left open"))),
                }
            }
        }
        self.union_ok = saved;
        self.depth -= 1;
        if args.len() > MAX_ARGS {
            return Err(self.unsupported(&format!("gives {bare} {} arguments; Excel 97-2003 allows {MAX_ARGS}", args.len())));
        }
        let bad_count = |min: u8, max: u8| -> Option<String> {
            let n = args.len();
            (n < usize::from(min) || n > usize::from(max)).then(|| {
                if min == max {
                    format!("gives {bare} {n} arguments; it takes {min}")
                } else if max == 255 {
                    format!("gives {bare} {n} arguments; it takes at least {min}")
                } else {
                    format!("gives {bare} {n} arguments; it takes {min} to {max}")
                }
            })
        };
        if let Some(f) = functions::lookup(bare) {
            if let Some(why) = bad_count(f.min, f.max) {
                return Err(self.invalid(&why));
            }
            return Ok(Node::Call { f, args });
        }
        match functions::lookup_called(bare) {
            Some(Called::Future { name, min, max, params }) => {
                if let Some(why) = bad_count(min, max) {
                    return Err(self.invalid(&why));
                }
                let index = self.book.future_index(name);
                Ok(Node::Future { name: index, params, args })
            }
            Some(Called::AddIn { name, min, max }) => {
                if let Some(why) = bad_count(min, max) {
                    return Err(self.invalid(&why));
                }
                let xti = self.book.add_in_xti();
                let index = self.book.add_in_index(name);
                Ok(Node::AddIn { xti, name: index, args })
            }
            None => Err(self.unsupported(&format!("uses {}, which Excel 97-2003 does not have", bare.to_ascii_uppercase()))),
        }
    }

    // ---- writing the tokens ----

    fn emit(&self, n: &Node, cls: Class, out: &mut Vec<u8>) -> Result<()> {
        match n {
            Node::Num(v) => {
                if v.fract() == 0.0 && (0.0..=65_535.0).contains(v) && !(*v == 0.0 && v.is_sign_negative()) {
                    out.push(0x1E);
                    out.extend_from_slice(&(*v as u16).to_le_bytes());
                } else {
                    out.push(0x1F);
                    out.extend_from_slice(&v.to_le_bytes());
                }
            }
            Node::Str(units) => {
                out.push(0x17);
                out.push(units.len() as u8);
                if units.iter().all(|u| *u < 0x100) {
                    out.push(0);
                    out.extend(units.iter().map(|u| *u as u8));
                } else {
                    out.push(1);
                    for u in units {
                        out.extend_from_slice(&u.to_le_bytes());
                    }
                }
            }
            Node::Bool(b) => out.extend_from_slice(&[0x1D, u8::from(*b)]),
            Node::Err(code) => out.extend_from_slice(&[0x1C, *code]),
            Node::Missing => out.push(0x16),
            Node::Ref { ixti, at } => {
                self.check_cell(at)?;
                match ixti {
                    None => {
                        self.need_sheet()?;
                        out.push(0x04 | cls as u8);
                    }
                    Some(x) => {
                        out.push(0x1A | cls as u8);
                        out.extend_from_slice(&x.to_le_bytes());
                    }
                }
                out.extend_from_slice(&(at.row as u16).to_le_bytes());
                out.extend_from_slice(&col_flags(at.col, at.col_abs, at.row_abs).to_le_bytes());
            }
            Node::Area { ixti, from, to } => {
                let (r1, c1) = (if to.row == u32::MAX { LAST_ROW } else { to.row }, if to.col == u32::MAX { LAST_COL } else { to.col });
                let (r0, c0) = (from.row, from.col);
                for (r, c) in [(r0, c0), (r1, c1)] {
                    if r > LAST_ROW || c > LAST_COL {
                        return Err(self.cell_limit());
                    }
                }
                match ixti {
                    None => {
                        self.need_sheet()?;
                        out.push(0x05 | cls as u8);
                    }
                    Some(x) => {
                        out.push(0x1B | cls as u8);
                        out.extend_from_slice(&x.to_le_bytes());
                    }
                }
                // The corners may be given in either order; each keeps its own `$` marks.
                let (top, bottom) = if r0 <= r1 { (from, to) } else { (to, from) };
                let (left, right) = if c0 <= c1 { (from, to) } else { (to, from) };
                out.extend_from_slice(&(r0.min(r1) as u16).to_le_bytes());
                out.extend_from_slice(&(r0.max(r1) as u16).to_le_bytes());
                out.extend_from_slice(&col_flags(c0.min(c1), left.col_abs, top.row_abs).to_le_bytes());
                out.extend_from_slice(&col_flags(c0.max(c1), right.col_abs, bottom.row_abs).to_le_bytes());
            }
            Node::Name(i) => {
                out.push(0x03 | cls as u8);
                out.extend_from_slice(&i.to_le_bytes());
            }
            Node::Unary(op, inner) => {
                self.emit(inner, if cls == Class::Array { Class::Array } else { Class::Value }, out)?;
                out.push(*op);
            }
            Node::Percent(inner) => {
                self.emit(inner, if cls == Class::Array { Class::Array } else { Class::Value }, out)?;
                out.push(0x14);
            }
            Node::Paren(inner) => {
                self.emit(inner, cls, out)?;
                out.push(0x15);
            }
            Node::Binary(op, a, b) => {
                let child = match *op {
                    ISECT | UNION | RANGE => Class::Ref,
                    _ if cls == Class::Array => Class::Array,
                    _ => Class::Value,
                };
                self.emit(a, child, out)?;
                self.emit(b, child, out)?;
                out.push(*op);
            }
            Node::Call { f, args } => self.emit_call(f, args, cls, out)?,
            Node::Future { name, params, args } => {
                out.push(0x03 | Class::Ref as u8);
                out.extend_from_slice(&name.to_le_bytes());
                for (i, a) in args.iter().enumerate() {
                    self.emit(a, param_class(params.as_bytes()[i.min(params.len() - 1)], cls), out)?;
                }
                out.push(0x02 | function_class(cls, false) as u8);
                out.push(args.len() as u8 + 1);
                out.extend_from_slice(&0x00FFu16.to_le_bytes());
            }
            Node::AddIn { xti, name, args } => {
                out.push(0x19 | Class::Ref as u8);
                out.extend_from_slice(&xti.to_le_bytes());
                out.extend_from_slice(&name.to_le_bytes());
                for a in args {
                    self.emit(a, if cls == Class::Array { Class::Array } else { Class::Value }, out)?;
                }
                out.push(0x02 | function_class(cls, false) as u8);
                out.push(args.len() as u8 + 1);
                out.extend_from_slice(&0x00FFu16.to_le_bytes());
            }
        }
        Ok(())
    }

    fn need_sheet(&self) -> Result<()> {
        if self.two_d {
            Ok(())
        } else {
            Err(self.invalid("has a reference without a sheet; a defined name must say which sheet, as Sheet1!A1"))
        }
    }

    fn cell_limit(&self) -> Error {
        self.unsupported("refers to a cell past row 65,536 or column IV, where Excel 97-2003 files end")
    }

    fn check_cell(&self, c: &Cell) -> Result<()> {
        if c.row > LAST_ROW || c.col > LAST_COL { Err(self.cell_limit()) } else { Ok(()) }
    }

    fn arg_bytes(&self, f: &Func, args: &[Node], cls: Class) -> Result<Vec<Vec<u8>>> {
        args.iter()
            .enumerate()
            .map(|(i, a)| {
                let mut v = Vec::new();
                self.emit(a, param_class(f.param(i), cls), &mut v)?;
                Ok(v)
            })
            .collect()
    }

    fn emit_call(&self, f: &Func, args: &[Node], cls: Class, out: &mut Vec<u8>) -> Result<()> {
        let parts = self.arg_bytes(f, args, cls)?;
        let token = function_class(cls, f.returns_ref) as u8;
        match f.name {
            // IF: the condition, then a jump over the branch not taken.
            "IF" => {
                out.extend_from_slice(&parts[0]);
                let true_part = &parts[1];
                out.extend_from_slice(&[0x19, 0x02]);
                out.extend_from_slice(&(true_part.len() as u16 + 4).to_le_bytes());
                out.extend_from_slice(true_part);
                out.extend_from_slice(&[0x19, 0x08]);
                match parts.get(2) {
                    Some(false_part) => {
                        out.extend_from_slice(&(false_part.len() as u16 + 7).to_le_bytes());
                        out.extend_from_slice(false_part);
                        out.extend_from_slice(&[0x19, 0x08, 0x03, 0x00]);
                    }
                    None => out.extend_from_slice(&3u16.to_le_bytes()),
                }
            }
            "CHOOSE" => {
                out.extend_from_slice(&parts[0]);
                let choices = &parts[1..];
                out.extend_from_slice(&[0x19, 0x04]);
                out.extend_from_slice(&(choices.len() as u16).to_le_bytes());
                let mut offset = (choices.len() as u16 + 1) * 2;
                out.extend_from_slice(&offset.to_le_bytes());
                for c in choices {
                    offset += c.len() as u16 + 4;
                    out.extend_from_slice(&offset.to_le_bytes());
                }
                // After each choice, a jump to the function token: over what is left, less one.
                let mut remaining: usize = choices.iter().map(|c| c.len() + 4).sum();
                for c in choices {
                    out.extend_from_slice(c);
                    remaining -= c.len() + 4;
                    out.extend_from_slice(&[0x19, 0x08]);
                    out.extend_from_slice(&((remaining + 3) as u16).to_le_bytes());
                }
            }
            // One argument of SUM has a token of its own.
            "SUM" if args.len() == 1 && !matches!(args[0], Node::Missing) => {
                out.extend_from_slice(&parts[0]);
                out.extend_from_slice(&[0x19, 0x10, 0x00, 0x00]);
                return Ok(());
            }
            _ => {
                for p in &parts {
                    out.extend_from_slice(p);
                }
            }
        }
        if f.fixed() {
            out.push(0x01 | token);
        } else {
            out.push(0x02 | token);
            out.push(args.len() as u8);
        }
        out.extend_from_slice(&f.id.to_le_bytes());
        Ok(())
    }
}

/// A column number with the flags that say whether it and its row are relative ([MS-XLS] ColRelU:
/// bit 14 is "column relative", bit 15 "row relative").
fn col_flags(col: u32, col_abs: bool, row_abs: bool) -> u16 {
    col as u16 | if col_abs { 0 } else { 0x4000 } | if row_abs { 0 } else { 0x8000 }
}

/// The class of an argument the function asks for, given the class asked of the function.
fn param_class(param: u8, cls: Class) -> Class {
    match param {
        b'R' => Class::Ref,
        b'A' => Class::Array,
        _ if cls == Class::Array => Class::Array,
        _ => Class::Value,
    }
}

/// The class of the token of a function itself.
fn function_class(cls: Class, returns_ref: bool) -> Class {
    match cls {
        Class::Array => Class::Array,
        Class::Ref if returns_ref => Class::Ref,
        _ => Class::Value,
    }
}
