//! Writing an `.ods` from the writer's in-memory workbook.
//!
//! The package is the usual OpenDocument one: `mimetype` first and stored, then `content.xml` (the
//! sheets and their automatic styles), `styles.xml`, `settings.xml` (freeze panes, zoom, gridlines),
//! `meta.xml` and the manifest. Anything an `.ods` cannot hold, or that is not built yet, is an
//! [`Error::Unsupported`] naming it: nothing is dropped quietly.

use std::collections::{BTreeSet, HashMap};
use std::fmt::Write as _;
use std::io::Write as _;

use super::MIMETYPE;
use super::formula::{area_address, to_openformula};
use super::numfmt::{Kind, to_data_style};
use crate::cell::{Area, MAX_COL};
use crate::error::{Error, Result};
use crate::write::{Align, BorderStyle, Cached, CellRec, Color, Data, Format, VAlign, Worksheet};

/// What writing needs from the workbook.
pub(crate) struct Input<'a> {
    pub sheets: &'a [Worksheet],
    pub format: &'a dyn Fn(u32) -> &'a Format,
    pub names: &'a [(String, String, Option<usize>)],
    pub title: Option<&'a str>,
    pub author: Option<&'a str>,
    pub active: usize,
    pub level: u32,
}

const DEFAULT_FONT: &str = "Calibri";

/// The style of an empty row that exists only to be hidden or sized: Excel reads such a row only when its
/// cells have an explicit number format.
const BLANK_STYLE: &str = "<number:number-style style:name=\"N0\"><number:number number:min-integer-digits=\"1\"/></number:number-style><style:style style:name=\"ce0\" style:family=\"table-cell\" style:parent-style-name=\"Default\" style:data-style-name=\"N0\"/>";

/// Merged areas may cover at most this many rows between them (each covered row is written out).
const MAX_MERGED_ROWS: u64 = 100_000;

fn no(what: &str, sheet: &str) -> Error {
    Error::Unsupported(format!("{what} on sheet {sheet:?} cannot be written to an .ods yet; write an .xlsx, or leave it out"))
}

/// Escapes text for element content and attribute values.
fn esc(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            c => out.push(c),
        }
    }
    out
}

fn check_supported(input: &Input<'_>) -> Result<()> {
    for ws in input.sheets {
        let name = &ws.name;
        if !ws.tables.is_empty() {
            return Err(no("a table", name));
        }
        if !ws.conditional.is_empty() {
            return Err(no("conditional formatting", name));
        }
        if !ws.validations.is_empty() {
            return Err(no("data validation", name));
        }
        if !ws.links.is_empty() {
            return Err(no("a hyperlink", name));
        }
        if !ws.notes.is_empty() {
            return Err(no("a note", name));
        }
        if !ws.drawings.is_empty() {
            return Err(no("a picture or chart", name));
        }
        if ws.filter.is_some() {
            return Err(no("an auto filter", name));
        }
        for c in &ws.cells {
            match c.data {
                Data::Rich(_) => return Err(no("rich text", name)),
                Data::Formula { dynamic: true, .. } => return Err(no("a dynamic array formula", name)),
                _ => {}
            }
        }
    }
    if let Some((name, ..)) = input.names.iter().find(|(_, _, sheet)| sheet.is_some()) {
        return Err(Error::Unsupported(format!("the sheet-level defined name {name:?} cannot be written to an .ods yet")));
    }
    Ok(())
}

/// A cell style that has been made: its name and what its number format shows.
struct CellStyle {
    name: String,
    kind: Kind,
}

/// The styles used so far, in the order they are written.
struct Book<'a> {
    format: &'a dyn Fn(u32) -> &'a Format,
    fonts: BTreeSet<String>,
    data_styles: String,
    by_code: HashMap<String, (Option<String>, Kind)>,
    cell_styles: String,
    by_id: HashMap<u32, CellStyle>,
    other_styles: String,
    next_other: usize,
}

fn pt(hundredths: u32) -> String {
    let mut s = format!("{:.2}", f64::from(hundredths) / 100.0);
    while s.ends_with('0') {
        s.pop();
    }
    if s.ends_with('.') {
        s.pop();
    }
    s
}

fn color(c: Color) -> String {
    format!("#{:06x}", c.0 & 0xFF_FFFF)
}

fn border(style: BorderStyle, c: Option<Color>) -> (String, bool) {
    let (width, line) = match style {
        BorderStyle::Thin => ("0.75pt", "solid"),
        BorderStyle::Medium => ("1.5pt", "solid"),
        BorderStyle::Thick => ("2.25pt", "solid"),
        BorderStyle::Dashed => ("0.75pt", "dashed"),
        BorderStyle::Dotted => ("0.75pt", "dotted"),
        BorderStyle::Double => ("2.25pt", "double"),
        BorderStyle::Hair => ("0.25pt", "solid"),
    };
    (format!("{width} {line} {}", color(c.unwrap_or(Color::BLACK))), style == BorderStyle::Double)
}

impl<'a> Book<'a> {
    fn new(format: &'a dyn Fn(u32) -> &'a Format) -> Self {
        let mut fonts = BTreeSet::new();
        fonts.insert(DEFAULT_FONT.to_string());
        Book {
            format,
            fonts,
            data_styles: String::new(),
            by_code: HashMap::new(),
            cell_styles: String::new(),
            by_id: HashMap::new(),
            other_styles: String::new(),
            next_other: 0,
        }
    }

    /// Makes sure the cell style for a format number exists. Format 0 is the default look: no style.
    fn ensure(&mut self, id: u32) -> Result<()> {
        if id == 0 || self.by_id.contains_key(&id) {
            return Ok(());
        }
        let f = (self.format)(id);
        let mut kind = Kind::Number;
        let mut data_name = None;
        if let Some(code) = &f.num_format {
            if !self.by_code.contains_key(code) {
                let name = format!("N{}", self.by_code.len() + 1);
                let entry = match to_data_style(code, &name)? {
                    Some(style) => {
                        self.data_styles.push_str(&style.xml);
                        (Some(name), style.kind)
                    }
                    None => (None, Kind::Number),
                };
                self.by_code.insert(code.clone(), entry);
            }
            let (name, k) = &self.by_code[code];
            kind = *k;
            data_name = name.clone();
        }
        let name = format!("ce{}", self.by_id.len() + 1);
        let mut xml = format!("<style:style style:name=\"{name}\" style:family=\"table-cell\" style:parent-style-name=\"Default\"");
        if let Some(d) = &data_name {
            let _ = write!(xml, " style:data-style-name=\"{d}\"");
        }
        xml.push('>');
        xml.push_str(&self.cell_properties(f)?);
        self.cell_styles.push_str(&xml);
        self.cell_styles.push_str("</style:style>");
        self.by_id.insert(id, CellStyle { name, kind });
        Ok(())
    }

    fn cell_properties(&mut self, f: &Format) -> Result<String> {
        let mut cell = String::new();
        if let Some(fill) = f.fill {
            let _ = write!(cell, " fo:background-color=\"{}\"", color(fill));
        }
        // Borders: the bottom edge may differ from the other three.
        let all = f.border.map(|(s, c)| border(s, c));
        let bottom = f.border_bottom.map(|(s, c)| border(s, c));
        match (&all, &bottom) {
            (Some((a, double)), None) => {
                let _ = write!(cell, " fo:border=\"{a}\"");
                if *double {
                    cell.push_str(" style:border-line-width=\"0.0014in 0.0007in 0.0014in\"");
                }
            }
            (Some((a, _)), Some((b, bdouble))) => {
                let _ = write!(cell, " fo:border-left=\"{a}\" fo:border-right=\"{a}\" fo:border-top=\"{a}\" fo:border-bottom=\"{b}\"");
                if *bdouble {
                    cell.push_str(" style:border-line-width-bottom=\"0.0014in 0.0007in 0.0014in\"");
                }
            }
            (None, Some((b, bdouble))) => {
                let _ = write!(cell, " fo:border-bottom=\"{b}\"");
                if *bdouble {
                    cell.push_str(" style:border-line-width-bottom=\"0.0014in 0.0007in 0.0014in\"");
                }
            }
            (None, None) => {}
        }
        if let Some(v) = f.valign {
            let _ = write!(
                cell,
                " style:vertical-align=\"{}\"",
                match v {
                    VAlign::Top => "top",
                    VAlign::Center => "middle",
                    VAlign::Bottom => "bottom",
                }
            );
        }
        if f.wrap {
            cell.push_str(" fo:wrap-option=\"wrap\"");
        }
        let mut paragraph = String::new();
        if let Some(a) = f.align {
            let name = match a {
                Align::Left => "start",
                Align::Center => "center",
                Align::Right => "end",
                Align::Justify => "justify",
                Align::Fill => return Err(Error::Unsupported("the fill alignment cannot be written to an .ods".into())),
                Align::CenterAcross => return Err(Error::Unsupported("centre across selection cannot be written to an .ods".into())),
            };
            cell.push_str(" style:text-align-source=\"fix\"");
            let _ = write!(paragraph, " fo:text-align=\"{name}\"");
        }
        if f.indent > 0 {
            let _ = write!(paragraph, " fo:margin-left=\"{:.3}cm\"", f64::from(f.indent) * 0.353);
        }
        let mut text = String::new();
        if let Some(name) = &f.font_name {
            self.fonts.insert(name.clone());
            let _ = write!(text, " style:font-name=\"{}\"", esc(name));
        }
        if let Some(size) = f.font_size {
            let _ = write!(text, " fo:font-size=\"{}pt\"", pt(size));
        }
        if f.bold {
            text.push_str(" fo:font-weight=\"bold\" style:font-weight-asian=\"bold\" style:font-weight-complex=\"bold\"");
        }
        if f.italic {
            text.push_str(" fo:font-style=\"italic\" style:font-style-asian=\"italic\" style:font-style-complex=\"italic\"");
        }
        if f.underline {
            text.push_str(
                " style:text-underline-style=\"solid\" style:text-underline-width=\"auto\" style:text-underline-color=\"font-color\"",
            );
        }
        if f.strike {
            text.push_str(" style:text-line-through-style=\"solid\"");
        }
        if let Some(c) = f.font_color {
            let _ = write!(text, " fo:color=\"{}\"", color(c));
        }
        let mut xml = String::new();
        if !cell.is_empty() {
            let _ = write!(xml, "<style:table-cell-properties{cell}/>");
        }
        if !paragraph.is_empty() {
            let _ = write!(xml, "<style:paragraph-properties{paragraph}/>");
        }
        if !text.is_empty() {
            let _ = write!(xml, "<style:text-properties{text}/>");
        }
        Ok(xml)
    }

    fn style(&self, id: u32) -> Option<&CellStyle> {
        self.by_id.get(&id)
    }

    /// A column, row or table style from its properties; returns the name.
    fn other(&mut self, family: &str, prefix: &str, properties: &str) -> String {
        self.next_other += 1;
        let name = format!("{prefix}{}", self.next_other);
        let _ = write!(self.other_styles, "<style:style style:name=\"{name}\" style:family=\"{family}\">{properties}</style:style>");
        name
    }
}

/// The date and time of a serial as ISO 8601, or `None` when it is not a date a file can hold.
fn date_text(n: f64) -> Option<String> {
    if !(1.0..2_958_466.0).contains(&n) {
        return None;
    }
    let d = crate::date::from_serial(n, false);
    if n.fract() == 0.0 {
        return Some(d.ymd());
    }
    let seconds = if d.second.fract() == 0.0 { format!("{:02}", d.second as u32) } else { format!("{:06.3}", d.second) };
    Some(format!("{}T{:02}:{:02}:{seconds}", d.ymd(), d.hour, d.minute))
}

/// A length of time, as ISO 8601: `PT30H15M00S`.
fn time_text(n: f64) -> Option<String> {
    if !(0.0..1.0e6).contains(&n) {
        return None;
    }
    let ms = (n * 86_400_000.0).round() as u64;
    let seconds = ms % 60_000;
    let s = if seconds.is_multiple_of(1000) { format!("{:02}", seconds / 1000) } else { format!("{:06.3}", seconds as f64 / 1000.0) };
    Some(format!("PT{}H{:02}M{s}S", ms / 3_600_000, ms / 60_000 % 60))
}

/// The attributes that give a number its type, and the text shown.
fn number_attrs(kind: Kind, n: f64) -> (String, String) {
    let shown = crate::read::format_number(n);
    match kind {
        Kind::Date => {
            if let Some(d) = date_text(n) {
                return (format!(" office:value-type=\"date\" office:date-value=\"{d}\""), d);
            }
        }
        Kind::Time => {
            if let Some(t) = time_text(n) {
                return (format!(" office:value-type=\"time\" office:time-value=\"{t}\""), shown);
            }
        }
        Kind::Percent => return (format!(" office:value-type=\"percentage\" office:value=\"{shown}\""), shown),
        _ => {}
    }
    (format!(" office:value-type=\"float\" office:value=\"{shown}\""), shown)
}

/// `<text:p>` elements for text: one for each line, with runs of spaces and tabs spelled out.
fn paragraphs(text: &str, out: &mut String) -> Result<()> {
    for line in text.split('\n') {
        let line = line.strip_suffix('\r').unwrap_or(line);
        out.push_str("<text:p>");
        let mut spaces = 0usize;
        let mut started = false;
        let flush = |out: &mut String, spaces: usize, started: bool, last: bool| {
            if spaces == 1 && started && !last {
                out.push(' ');
            } else if spaces > 0 {
                let _ = write!(out, "<text:s text:c=\"{spaces}\"/>");
            }
        };
        for c in line.chars() {
            if c == ' ' {
                spaces += 1;
                continue;
            }
            flush(out, spaces, started, false);
            spaces = 0;
            started = true;
            match c {
                '\t' => out.push_str("<text:tab/>"),
                '&' => out.push_str("&amp;"),
                '<' => out.push_str("&lt;"),
                '>' => out.push_str("&gt;"),
                c if c < ' ' || c == '\u{FFFE}' || c == '\u{FFFF}' => {
                    return Err(Error::Unsupported(format!(
                        "text with the control character U+{:04X} cannot be written to an .ods",
                        c as u32
                    )));
                }
                c => out.push(c),
            }
        }
        flush(out, spaces, started, true);
        out.push_str("</text:p>");
    }
    Ok(())
}

/// What a cell's content adds to its start tag, and its body.
fn content(ws: &Worksheet, rec: &CellRec, kind: Kind, formulas: &mut HashMap<u32, String>) -> Result<(String, String)> {
    let mut attrs = String::new();
    let mut body = String::new();
    let cached = match rec.data {
        Data::Number(n) => {
            let (a, shown) = number_attrs(kind, n);
            attrs = a;
            let _ = write!(body, "<text:p>{shown}</text:p>");
            return Ok((attrs, body));
        }
        Data::Text(id) => Cached::Text(id),
        Data::Bool(b) => Cached::Bool(b),
        Data::Error(e) => Cached::Error(e),
        Data::Blank | Data::Rich(_) => return Ok((attrs, body)),
        Data::Formula { id, cached, .. } => {
            let text = match formulas.get(&id) {
                Some(t) => t.clone(),
                None => {
                    let t = format!("of:={}", to_openformula(&ws.formulas.items[id as usize])?);
                    formulas.insert(id, t.clone());
                    t
                }
            };
            let _ = write!(attrs, " table:formula=\"{}\"", esc(&text));
            cached
        }
    };
    match cached {
        Cached::None => {}
        Cached::Number(n) => {
            let (a, shown) = number_attrs(kind, n);
            attrs.push_str(&a);
            let _ = write!(body, "<text:p>{shown}</text:p>");
        }
        Cached::Text(id) => {
            let text = match rec.data {
                Data::Text(_) => &ws.texts.items[id as usize],
                _ => &ws.results.items[id as usize],
            };
            attrs.push_str(" office:value-type=\"string\"");
            if !text.is_empty() {
                paragraphs(text, &mut body)?;
            }
        }
        Cached::Bool(b) => {
            let v = if b { "true" } else { "false" };
            let _ = write!(attrs, " office:value-type=\"boolean\" office:boolean-value=\"{v}\"");
            let _ = write!(body, "<text:p>{}</text:p>", v.to_ascii_uppercase());
        }
        Cached::Error(e) => {
            let _ = write!(attrs, " office:value-type=\"error\" office:string-value=\"{}\" calcext:value-type=\"error\"", esc(e.as_str()));
            let _ = write!(body, "<text:p>{}</text:p>", esc(e.as_str()));
        }
    }
    Ok((attrs, body))
}

/// A column's width in inches: Excel's characters, plus its five pixels of padding, at 96 to the inch.
fn column_width(chars: f64) -> f64 {
    let px = if chars < 1.0 { (chars * 12.0 + 0.5).floor() } else { (chars * 7.0 + 0.5).floor() + 5.0 };
    px / 96.0
}

fn repeated(tag: &str, n: u32, attrs: &str) -> String {
    if n > 1 { format!("<{tag}{attrs} table:number-columns-repeated=\"{n}\"/>") } else { format!("<{tag}{attrs}/>") }
}

/// A cell to write: its column, its record if it has one, and the rows and columns it merges.
type Item<'a> = (u16, Option<&'a CellRec>, Option<(u32, u16)>);

fn write_sheet(book: &mut Book<'_>, ws: &Worksheet, out: &mut String) -> Result<()> {
    // The cells in order; a later write to a cell wins.
    let mut cells: Vec<CellRec> = ws.cells.clone();
    if !cells.windows(2).all(|w| (w[0].row, w[0].col) < (w[1].row, w[1].col)) {
        cells.sort_by_key(|c| (c.row, c.col));
        let mut kept: Vec<CellRec> = Vec::with_capacity(cells.len());
        for c in cells {
            match kept.last_mut() {
                Some(last) if last.row == c.row && last.col == c.col => *last = c,
                _ => kept.push(c),
            }
        }
        cells = kept;
    }
    // A blank cell with the default look says nothing.
    cells.retain(|c| !(matches!(c.data, Data::Blank) && c.style == 0));

    let mut last_style = u32::MAX;
    for c in &cells {
        if c.style != last_style {
            book.ensure(c.style)?;
            last_style = c.style;
        }
    }
    for c in &ws.cols {
        if let Some(s) = c.style {
            book.ensure(s)?;
        }
    }
    for r in ws.rows.values() {
        if let Some(s) = r.style {
            book.ensure(s)?;
        }
    }

    // Merged areas, top to bottom.
    let mut merges: Vec<Area> = ws.merges.clone();
    merges.sort_by_key(|m| (m.first_row, m.first_col));
    let covered_rows: u64 = merges.iter().map(|m| u64::from(m.last_row - m.first_row) + 1).sum();
    if covered_rows > MAX_MERGED_ROWS {
        return Err(Error::Unsupported(format!("the merged areas on sheet {:?} cover too many rows to write to an .ods", ws.name)));
    }

    // The table's style: visibility and tab colour.
    let mut props =
        format!("<style:table-properties table:display=\"{}\" style:writing-mode=\"lr-tb\"", if ws.hidden { "false" } else { "true" });
    if let Some(c) = ws.tab_color {
        let _ = write!(props, " tableooo:tab-color=\"{}\"", color(c));
    }
    props.push_str("/>");
    let table_style = book.other("table", "ta", &props);

    let _ = write!(out, "<table:table table:name=\"{}\" table:style-name=\"{table_style}\">", esc(&ws.name));

    // Columns.
    let default_width =
        book.other("table-column", "co", &format!("<style:table-column-properties style:column-width=\"{:.4}in\"/>", 64.0 / 96.0));
    let mut next = 0u32;
    for c in &ws.cols {
        if u32::from(c.first) > next {
            out.push_str(&repeated("table:table-column", u32::from(c.first) - next, &format!(" table:style-name=\"{default_width}\"")));
        }
        let style = match c.width {
            Some(w) => book.other(
                "table-column",
                "co",
                &format!("<style:table-column-properties style:column-width=\"{:.4}in\"/>", column_width(w)),
            ),
            None => default_width.clone(),
        };
        let mut attrs = format!(" table:style-name=\"{style}\"");
        if c.hidden {
            attrs.push_str(" table:visibility=\"collapse\"");
        }
        if let Some(s) = c.style.and_then(|s| book.style(s)) {
            let _ = write!(attrs, " table:default-cell-style-name=\"{}\"", s.name);
        }
        out.push_str(&repeated("table:table-column", u32::from(c.last - c.first) + 1, &attrs));
        next = u32::from(c.last) + 1;
    }
    if next <= u32::from(MAX_COL) {
        out.push_str(&repeated("table:table-column", u32::from(MAX_COL) + 1 - next, &format!(" table:style-name=\"{default_width}\"")));
    }

    // Rows: every row that has cells, a height or hiding, or that a merge reaches.
    let mut spans: Vec<(u32, std::ops::Range<usize>)> = Vec::new();
    let mut i = 0;
    while i < cells.len() {
        let row = cells[i].row;
        let start = i;
        while i < cells.len() && cells[i].row == row {
            i += 1;
        }
        spans.push((row, start..i));
    }
    let mut rows: BTreeSet<u32> = spans.iter().map(|(r, _)| *r).collect();
    rows.extend(ws.rows.keys().copied());
    for m in &merges {
        rows.extend(m.first_row..=m.last_row);
    }
    let by_row: HashMap<u32, std::ops::Range<usize>> = spans.into_iter().collect();

    let mut formulas: HashMap<u32, String> = HashMap::new();
    let mut row_styles: HashMap<(u32, bool), String> = HashMap::new();
    let mut active: Vec<Area> = Vec::new();
    let mut next_merge = 0usize;
    let mut next_row = 0u32;
    let mut wrote_any = false;
    for &row in &rows {
        if row > next_row {
            let gap = row - next_row;
            let attrs = if gap > 1 { format!(" table:number-rows-repeated=\"{gap}\"") } else { String::new() };
            let _ = write!(out, "<table:table-row{attrs}><table:table-cell/></table:table-row>");
        }
        next_row = row + 1;
        wrote_any = true;

        while next_merge < merges.len() && merges[next_merge].first_row <= row {
            active.push(merges[next_merge]);
            next_merge += 1;
        }
        active.retain(|m| m.last_row >= row);
        let mut covered: Vec<(u16, u16)> = Vec::new();
        let mut origins: Vec<(u16, u32, u16)> = Vec::new();
        for m in &active {
            if m.first_row == row {
                origins.push((m.first_col, m.last_row - m.first_row + 1, m.last_col - m.first_col + 1));
                if m.last_col > m.first_col {
                    covered.push((m.first_col + 1, m.last_col));
                }
            } else {
                covered.push((m.first_col, m.last_col));
            }
        }
        covered.sort_unstable();
        origins.sort_unstable();

        let info = ws.rows.get(&row);
        let mut attrs = String::new();
        if let Some(i) = info {
            // Excel reads a row's hiding and size only when the row has a style of its own.
            let (key, optimal) = match i.height {
                Some(h) => ((h * 100.0).round() as u32, false),
                None => (1500, true),
            };
            let name = row_styles.entry((key, optimal)).or_insert_with(|| {
                book.other(
                    "table-row",
                    "ro",
                    &format!("<style:table-row-properties style:row-height=\"{}pt\" style:use-optimal-row-height=\"{optimal}\"/>", pt(key)),
                )
            });
            let _ = write!(attrs, " table:style-name=\"{name}\"");
        }
        if info.is_some_and(|i| i.hidden) {
            attrs.push_str(" table:visibility=\"collapse\"");
        }
        if let Some(s) = info.and_then(|i| i.style).and_then(|s| book.style(s)) {
            let _ = write!(attrs, " table:default-cell-style-name=\"{}\"", s.name);
        }
        let _ = write!(out, "<table:table-row{attrs}>");

        // The row's cells and the origins of merges that have no cell of their own.
        let recs: &[CellRec] = by_row.get(&row).map_or(&[], |r| &cells[r.clone()]);
        let mut items: Vec<Item<'_>> = Vec::with_capacity(recs.len() + origins.len());
        let mut o = 0;
        for rec in recs {
            while o < origins.len() && origins[o].0 < rec.col {
                items.push((origins[o].0, None, Some((origins[o].1, origins[o].2))));
                o += 1;
            }
            let span = if o < origins.len() && origins[o].0 == rec.col {
                o += 1;
                Some((origins[o - 1].1, origins[o - 1].2))
            } else {
                None
            };
            items.push((rec.col, Some(rec), span));
        }
        while o < origins.len() {
            items.push((origins[o].0, None, Some((origins[o].1, origins[o].2))));
            o += 1;
        }

        let in_cover = |col: u16| covered.iter().any(|&(a, b)| a <= col && col <= b);
        // Empty and covered cells for columns from..to; at the end of the row only the covered ones.
        let gap = |out: &mut String, from: u32, to: u32, trailing: bool| {
            let mut pos = from;
            for &(a, b) in &covered {
                let (a, b) = (u32::from(a), u32::from(b) + 1);
                if b <= pos || a >= to {
                    continue;
                }
                let a = a.max(pos);
                if a > pos && !trailing {
                    out.push_str(&repeated("table:table-cell", a - pos, ""));
                }
                let b = b.min(to);
                out.push_str(&repeated("table:covered-table-cell", b - a, ""));
                pos = b;
            }
            if pos < to && !trailing {
                out.push_str(&repeated("table:table-cell", to - pos, ""));
            }
        };

        let mut next_col = 0u32;
        let mut any = false;
        for (col, rec, span) in items {
            gap(out, next_col, u32::from(col), false);
            next_col = u32::from(col) + 1;
            any = true;
            let style = rec.and_then(|r| book.style(r.style));
            let mut tag_attrs = String::new();
            if let Some(s) = style {
                let _ = write!(tag_attrs, " table:style-name=\"{}\"", s.name);
            }
            if in_cover(col) {
                // Only the top-left cell of a merged area holds a value; the others can't.
                let _ = write!(out, "<table:covered-table-cell{tag_attrs}/>");
                continue;
            }
            if let Some((rows, cols)) = span {
                let _ = write!(tag_attrs, " table:number-columns-spanned=\"{cols}\" table:number-rows-spanned=\"{rows}\"");
            }
            let (value_attrs, body) = match rec {
                Some(rec) => content(ws, rec, style.map_or(Kind::Number, |s| s.kind), &mut formulas)?,
                None => (String::new(), String::new()),
            };
            if body.is_empty() {
                let _ = write!(out, "<table:table-cell{tag_attrs}{value_attrs}/>");
            } else {
                let _ = write!(out, "<table:table-cell{tag_attrs}{value_attrs}>{body}</table:table-cell>");
            }
        }
        let end = covered.iter().map(|&(_, b)| u32::from(b) + 1).max().unwrap_or(0);
        gap(out, next_col, end, true);
        if !any && covered.is_empty() {
            out.push_str("<table:table-cell table:style-name=\"ce0\" table:number-columns-repeated=\"16384\"/>");
        }
        out.push_str("</table:table-row>");
    }
    if !wrote_any {
        out.push_str("<table:table-row><table:table-cell/></table:table-row>");
    }
    out.push_str("</table:table>");
    Ok(())
}

fn named_expressions(input: &Input<'_>) -> Result<String> {
    if input.names.is_empty() {
        return Ok(String::new());
    }
    let base = format!("${}.$A$1", super::formula::sheet_prefix(&input.sheets[0].name));
    let mut out = String::from("<table:named-expressions>");
    for (name, formula, _) in input.names {
        match area_address(formula) {
            Some(address) => {
                let first = address.split(':').next().unwrap_or(&address).to_string();
                let _ = write!(
                    out,
                    "<table:named-range table:name=\"{}\" table:base-cell-address=\"{}\" table:cell-range-address=\"{}\"/>",
                    esc(name),
                    esc(&first),
                    esc(&address)
                );
            }
            None => {
                let _ = write!(
                    out,
                    "<table:named-expression table:name=\"{}\" table:base-cell-address=\"{}\" table:expression=\"of:={}\"/>",
                    esc(name),
                    esc(&base),
                    esc(&to_openformula(formula)?)
                );
            }
        }
    }
    out.push_str("</table:named-expressions>");
    Ok(out)
}

fn settings(input: &Input<'_>) -> Option<String> {
    let any = input.active > 0 || input.sheets.iter().any(|ws| ws.freeze.is_some() || ws.zoom.is_some() || !ws.gridlines);
    if !any {
        return None;
    }
    let item = |name: &str, kind: &str, value: &str| {
        format!("<config:config-item config:name=\"{name}\" config:type=\"{kind}\">{value}</config:config-item>")
    };
    let mut tables = String::new();
    for ws in input.sheets {
        let mut e = format!("<config:config-item-map-entry config:name=\"{}\">", esc(&ws.name));
        if let Some((rows, cols)) = ws.freeze {
            let h = if cols > 0 { 2 } else { 0 };
            let v = if rows > 0 { 2 } else { 0 };
            e.push_str(&item("HorizontalSplitMode", "short", &h.to_string()));
            e.push_str(&item("VerticalSplitMode", "short", &v.to_string()));
            e.push_str(&item("HorizontalSplitPosition", "int", &cols.to_string()));
            e.push_str(&item("VerticalSplitPosition", "int", &rows.to_string()));
            e.push_str(&item("ActiveSplitRange", "short", if rows > 0 { "2" } else { "1" }));
            e.push_str(&item("PositionLeft", "int", "0"));
            e.push_str(&item("PositionRight", "int", &cols.to_string()));
            e.push_str(&item("PositionTop", "int", "0"));
            e.push_str(&item("PositionBottom", "int", &rows.to_string()));
        }
        if let Some(z) = ws.zoom {
            e.push_str(&item("ZoomType", "short", "0"));
            e.push_str(&item("ZoomValue", "int", &z.to_string()));
        }
        if !ws.gridlines {
            e.push_str(&item("ShowGrid", "boolean", "false"));
        }
        e.push_str("</config:config-item-map-entry>");
        tables.push_str(&e);
    }
    let active = input.sheets.get(input.active).map_or("", |ws| ws.name.as_str());
    Some(format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-settings xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:config=\"urn:oasis:names:tc:opendocument:xmlns:config:1.0\" office:version=\"1.3\"><office:settings><config:config-item-set config:name=\"ooo:view-settings\"><config:config-item-map-indexed config:name=\"Views\"><config:config-item-map-entry>{}<config:config-item-map-named config:name=\"Tables\">{tables}</config:config-item-map-named>{}</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>",
        item("ViewId", "string", "view1"),
        item("ActiveTable", "string", &esc(active)),
    ))
}

const NAMESPACES: &str = "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:of=\"urn:oasis:names:tc:opendocument:xmlns:of:1.2\" xmlns:calcext=\"urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0\" xmlns:tableooo=\"http://openoffice.org/2009/table\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\"";

fn font_faces(fonts: &BTreeSet<String>) -> String {
    let mut out = String::from("<office:font-face-decls>");
    for f in fonts {
        let _ = write!(out, "<style:font-face style:name=\"{0}\" svg:font-family=\"{0}\"/>", esc(f));
    }
    out.push_str("</office:font-face-decls>");
    out
}

/// A moment in W3C form, for the file's creation date.
fn now() -> String {
    let secs = std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d| d.as_secs()).unwrap_or(0);
    let (y, m, d) = crate::date::civil_from_days((secs / 86_400) as i64);
    let rem = secs % 86_400;
    format!("{y:04}-{m:02}-{d:02}T{:02}:{:02}:{:02}Z", rem / 3600, rem % 3600 / 60, rem % 60)
}

pub(crate) fn to_bytes(input: Input<'_>) -> Result<Vec<u8>> {
    check_supported(&input)?;
    let mut book = Book::new(input.format);
    let mut body = String::new();
    for ws in input.sheets {
        write_sheet(&mut book, ws, &mut body)?;
    }
    body.push_str(&named_expressions(&input)?);

    let content = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-content {NAMESPACES} office:version=\"1.3\">{}<office:automatic-styles>{}{}{}{}</office:automatic-styles><office:body><office:spreadsheet>{body}</office:spreadsheet></office:body></office:document-content>",
        font_faces(&book.fonts),
        book.other_styles,
        BLANK_STYLE,
        book.data_styles,
        book.cell_styles,
    );
    let styles = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-styles {NAMESPACES} office:version=\"1.3\">{}<office:styles><style:default-style style:family=\"table-cell\"><style:text-properties style:font-name=\"{DEFAULT_FONT}\" fo:font-size=\"11pt\"/></style:default-style><style:style style:name=\"Default\" style:family=\"table-cell\"/></office:styles><office:automatic-styles><style:page-layout style:name=\"Mpm1\"/></office:automatic-styles><office:master-styles><style:master-page style:name=\"Default\" style:page-layout-name=\"Mpm1\"/></office:master-styles></office:document-styles>",
        font_faces(&book.fonts),
    );
    let mut meta = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-meta {NAMESPACES} office:version=\"1.3\"><office:meta><meta:generator>excel (Rust crate)</meta:generator>"
    );
    if let Some(t) = input.title {
        let _ = write!(meta, "<dc:title>{}</dc:title>", esc(t));
    }
    if let Some(a) = input.author {
        let _ = write!(meta, "<meta:initial-creator>{0}</meta:initial-creator><dc:creator>{0}</dc:creator>", esc(a));
    }
    let _ = write!(meta, "<meta:creation-date>{0}</meta:creation-date><dc:date>{0}</dc:date></office:meta></office:document-meta>", now());

    let mut manifest = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\" manifest:version=\"1.3\">",
    );
    let settings = settings(&input);
    let _ = write!(manifest, "<manifest:file-entry manifest:full-path=\"/\" manifest:version=\"1.3\" manifest:media-type=\"{MIMETYPE}\"/>");
    for name in ["content.xml", "styles.xml", "meta.xml"].into_iter().chain(settings.as_ref().map(|_| "settings.xml")) {
        let _ = write!(manifest, "<manifest:file-entry manifest:full-path=\"{name}\" manifest:media-type=\"text/xml\"/>");
    }
    manifest.push_str("</manifest:manifest>");

    let mut files: Vec<(&str, Vec<u8>)> = vec![
        ("mimetype", MIMETYPE.as_bytes().to_vec()),
        ("content.xml", content.into_bytes()),
        ("styles.xml", styles.into_bytes()),
        ("meta.xml", meta.into_bytes()),
    ];
    if let Some(s) = settings {
        files.push(("settings.xml", s.into_bytes()));
    }
    files.push(("META-INF/manifest.xml", manifest.into_bytes()));
    package(&files, input.level)
}

/// A zip file of the parts, the first one stored and the rest compressed.
fn package(files: &[(&str, Vec<u8>)], level: u32) -> Result<Vec<u8>> {
    let secs = std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d| d.as_secs()).unwrap_or(0);
    let (y, m, d) = crate::date::civil_from_days((secs / 86_400) as i64);
    let rem = secs % 86_400;
    let time = ((rem / 3600) << 11 | (rem % 3600 / 60) << 5 | ((rem % 60) / 2)) as u16;
    let date = (((y - 1980).clamp(0, 127) as u16) << 9) | ((m as u16) << 5) | d as u16;

    let mut out: Vec<u8> = Vec::new();
    let mut central: Vec<u8> = Vec::new();
    for (i, (name, data)) in files.iter().enumerate() {
        let (method, packed): (u16, Vec<u8>) = if i == 0 {
            (0, data.clone())
        } else {
            let mut e = flate2::write::DeflateEncoder::new(Vec::new(), flate2::Compression::new(level.clamp(1, 9)));
            e.write_all(data)?;
            (8, e.finish()?)
        };
        if out.len() > u32::MAX as usize || packed.len() > u32::MAX as usize {
            return Err(Error::Unsupported("workbooks over 4 GB are not supported".into()));
        }
        let crc = crc32fast::hash(data);
        let offset = out.len() as u32;
        let mut header = Vec::with_capacity(30 + name.len());
        header.extend_from_slice(&0x0403_4B50u32.to_le_bytes());
        header.extend_from_slice(&20u16.to_le_bytes());
        header.extend_from_slice(&0u16.to_le_bytes());
        header.extend_from_slice(&method.to_le_bytes());
        header.extend_from_slice(&time.to_le_bytes());
        header.extend_from_slice(&date.to_le_bytes());
        header.extend_from_slice(&crc.to_le_bytes());
        header.extend_from_slice(&(packed.len() as u32).to_le_bytes());
        header.extend_from_slice(&(data.len() as u32).to_le_bytes());
        header.extend_from_slice(&(name.len() as u16).to_le_bytes());
        header.extend_from_slice(&0u16.to_le_bytes());
        header.extend_from_slice(name.as_bytes());
        out.extend_from_slice(&header);
        out.extend_from_slice(&packed);

        central.extend_from_slice(&0x0201_4B50u32.to_le_bytes());
        central.extend_from_slice(&20u16.to_le_bytes());
        central.extend_from_slice(&header[4..30]);
        central.extend_from_slice(&0u16.to_le_bytes()); // comment
        central.extend_from_slice(&0u16.to_le_bytes()); // disk
        central.extend_from_slice(&0u16.to_le_bytes()); // internal attributes
        central.extend_from_slice(&0u32.to_le_bytes()); // external attributes
        central.extend_from_slice(&offset.to_le_bytes());
        central.extend_from_slice(name.as_bytes());
    }
    let dir = out.len() as u32;
    out.extend_from_slice(&central);
    out.extend_from_slice(&0x0605_4B50u32.to_le_bytes());
    out.extend_from_slice(&[0, 0, 0, 0]);
    out.extend_from_slice(&(files.len() as u16).to_le_bytes());
    out.extend_from_slice(&(files.len() as u16).to_le_bytes());
    out.extend_from_slice(&(central.len() as u32).to_le_bytes());
    out.extend_from_slice(&dir.to_le_bytes());
    out.extend_from_slice(&0u16.to_le_bytes());
    Ok(out)
}
