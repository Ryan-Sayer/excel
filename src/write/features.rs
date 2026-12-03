//! Hyperlinks, notes, plain-range autofilters and rich text on a worksheet.
//!
//! None of this costs anything for a sheet that does not use it: each feature keeps its own small
//! list on the worksheet, and the cells themselves are written exactly as before.

use super::format::{Color, Format, FormatId, run_properties_xml};
use super::sheet::{Data, Worksheet, too_long};
use crate::cell::{Area, MAX_COL, MAX_ROW, col_name};
use crate::error::{Error, Result};
use crate::escape::{escape, escape_attr_into, escape_into};

/// The style number a link cell carries until the workbook swaps in Excel's blue underlined look.
pub(crate) const LINK_STYLE: u32 = u32::MAX;

/// Excel refuses a link address longer than this.
const MAX_URL: usize = 2079;
/// Excel refuses a link to a place in the workbook longer than this.
const MAX_LOCATION: usize = 255;
/// Excel keeps at most this many links on a sheet.
const MAX_LINKS: usize = 65_530;
/// Excel's limit on the text in a cell or note.
const MAX_TEXT: usize = 32_767;

// ---------------------------------------------------------------------------------------------
// Relationships of one sheet
// ---------------------------------------------------------------------------------------------

/// The relationships of one sheet part (`xl/worksheets/_rels/sheetN.xml.rels`): tables, external
/// links, notes, and anything else the sheet points at. `add` hands back the `rIdN` to use.
#[derive(Default)]
pub(crate) struct SheetRels {
    list: Vec<Rel>,
}

struct Rel {
    kind: &'static str,
    target: String,
    external: bool,
}

impl SheetRels {
    /// Adds a relationship and returns its id. `kind` is the last part of the relationship type
    /// (`table`, `hyperlink`, `comments`, `vmlDrawing`, `drawing`, …); `target` is relative to the
    /// sheet part, or an address when `external`.
    pub fn add(&mut self, kind: &'static str, target: String, external: bool) -> String {
        self.list.push(Rel { kind, target, external });
        format!("rId{}", self.list.len())
    }

    pub fn is_empty(&self) -> bool {
        self.list.is_empty()
    }

    /// The `<Relationship>` elements.
    pub fn inner_xml(&self) -> String {
        let mut x = String::new();
        for (i, r) in self.list.iter().enumerate() {
            let mode = if r.external { " TargetMode=\"External\"" } else { "" };
            x.push_str(&format!(
                "<Relationship Id=\"rId{}\" Type=\"{}/{}\" Target=\"{}\"{mode}/>",
                i + 1,
                super::REL,
                r.kind,
                escape(&r.target)
            ));
        }
        x
    }
}

// ---------------------------------------------------------------------------------------------
// Hyperlinks
// ---------------------------------------------------------------------------------------------

#[derive(Debug, Clone)]
enum Target {
    External(String),
    Internal(String),
}

/// A link in a cell: to a web page, an email address, a file, or a place in the workbook.
///
/// ```
/// use excel::write::Hyperlink;
/// let site = Hyperlink::url("https://example.com").text("Example").tip("Our site");
/// let rates = Hyperlink::internal("Rates!A1");
/// ```
#[derive(Debug, Clone)]
pub struct Hyperlink {
    target: Target,
    text: Option<String>,
    tip: Option<String>,
}

impl Hyperlink {
    /// A link outside the workbook: `https://…`, `mailto:someone@example.com`, or a file
    /// (`file:///C:/Reports/Sales.xlsx`). Excel allows up to 2,079 characters;
    /// [`Worksheet::hyperlink`] checks it.
    pub fn url(address: &str) -> Self {
        Hyperlink { target: Target::External(address.to_string()), text: None, tip: None }
    }

    /// A link to a place in this workbook: `Rates!A1`, `'Sales 2026'!B2:C9`, or a defined name. Excel
    /// allows up to 255 characters; [`Worksheet::hyperlink`] checks it. The place is not checked to exist.
    pub fn internal(location: &str) -> Self {
        Hyperlink { target: Target::Internal(location.to_string()), text: None, tip: None }
    }

    /// What the cell shows. The address is the default.
    pub fn text(mut self, text: &str) -> Self {
        self.text = Some(text.to_string());
        self
    }

    /// The tip Excel shows when the pointer rests on the cell.
    pub fn tip(mut self, tip: &str) -> Self {
        self.tip = Some(tip.to_string());
        self
    }

    fn address(&self) -> &str {
        match &self.target {
            Target::External(a) | Target::Internal(a) => a,
        }
    }
}

pub(crate) struct LinkRec {
    pub row: u32,
    pub col: u16,
    /// Index of the cell record, so the default link look can be set once the workbook knows it.
    pub cell: usize,
    link: Hyperlink,
    pub default_style: bool,
}

impl LinkRec {
    pub fn is_external(&self) -> bool {
        matches!(self.link.target, Target::External(_))
    }

    pub fn external_target(&self) -> &str {
        self.link.address()
    }
}

/// Excel's own look for a link: blue and underlined.
pub(crate) fn link_format() -> Format {
    Format::new().underline().font_color(Color::rgb(0x0563C1))
}

/// The `<hyperlinks>` element, when the sheet has links. `rids` holds, for each link, the
/// relationship id of an external one.
pub(crate) fn render_hyperlinks(out: &mut Vec<u8>, links: &[LinkRec], rids: &[Option<String>]) {
    if links.is_empty() {
        return;
    }
    out.extend_from_slice(b"<hyperlinks>");
    for (l, rid) in links.iter().zip(rids) {
        out.extend_from_slice(b"<hyperlink ref=\"");
        out.extend_from_slice(crate::cell::cell_name(l.row, l.col).as_bytes());
        out.push(b'"');
        match rid {
            Some(id) => out.extend_from_slice(format!(" r:id=\"{id}\"").as_bytes()),
            None => {
                out.extend_from_slice(b" location=\"");
                escape_attr_into(out, l.link.address());
                out.push(b'"');
            }
        }
        if let Some(tip) = &l.link.tip {
            out.extend_from_slice(b" tooltip=\"");
            escape_attr_into(out, tip);
            out.push(b'"');
        }
        out.extend_from_slice(b"/>");
    }
    out.extend_from_slice(b"</hyperlinks>");
}

// ---------------------------------------------------------------------------------------------
// Notes
// ---------------------------------------------------------------------------------------------

/// A note on a cell (Excel's yellow box that appears when you point at the cell), for
/// [`Worksheet::note`]. (Excel calls the threaded kind "comments"; these are the older notes.)
///
/// ```
/// use excel::write::Note;
/// let note = Note::new("Checked against the bank statement").author("Alex").size(220, 90);
/// ```
#[derive(Debug, Clone)]
pub struct Note {
    text: String,
    author: Option<String>,
    width: u32,
    height: u32,
}

impl Note {
    /// A note with this text, up to 32,767 characters ([`Worksheet::note`] checks it). It is hidden
    /// until the pointer rests on the cell.
    pub fn new(text: &str) -> Self {
        Note { text: text.to_string(), author: None, width: 144, height: 79 }
    }

    /// Who wrote it (shown in Excel's status bar and kept with the note).
    pub fn author(mut self, author: &str) -> Self {
        self.author = Some(author.to_string());
        self
    }

    /// The size of the box in pixels, kept between 20 and 2,000 each way. The default is 144 by 79, as
    /// Excel makes it.
    pub fn size(mut self, width: u32, height: u32) -> Self {
        self.width = width.clamp(20, 2000);
        self.height = height.clamp(20, 2000);
        self
    }
}

pub(crate) struct NoteRec {
    pub row: u32,
    pub col: u16,
    note: Note,
}

/// `xl/commentsN.xml`: the authors and the text of each note.
pub(crate) fn comments_xml(notes: &[NoteRec]) -> Vec<u8> {
    let mut authors: Vec<&str> = Vec::new();
    let ids: Vec<usize> = notes
        .iter()
        .map(|n| {
            let a = n.note.author.as_deref().unwrap_or("");
            authors.iter().position(|x| *x == a).unwrap_or_else(|| {
                authors.push(a);
                authors.len() - 1
            })
        })
        .collect();
    let mut out: Vec<u8> = Vec::new();
    out.extend_from_slice(b"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><authors>");
    for a in &authors {
        out.extend_from_slice(b"<author>");
        escape_into(&mut out, a);
        out.extend_from_slice(b"</author>");
    }
    out.extend_from_slice(b"</authors><commentList>");
    for (n, author) in notes.iter().zip(ids) {
        out.extend_from_slice(
            format!("<comment ref=\"{}\" authorId=\"{author}\" shapeId=\"0\"><text><r><rPr><sz val=\"9\"/><color indexed=\"81\"/><rFont val=\"Tahoma\"/><family val=\"2\"/></rPr><t xml:space=\"preserve\">", crate::cell::cell_name(n.row, n.col))
                .as_bytes(),
        );
        escape_into(&mut out, &n.note.text);
        out.extend_from_slice(b"</t></r></text></comment>");
    }
    out.extend_from_slice(b"</commentList></comments>");
    out
}

/// How many blocks of 1,024 shape numbers a sheet's notes take.
pub(crate) fn vml_blocks(notes: &[NoteRec]) -> usize {
    notes.len().div_ceil(1024).max(1)
}

/// `xl/drawings/vmlDrawingN.vml`: one hidden box per note. Shape numbers come in blocks of 1,024
/// named in `idmap`; this sheet's notes use blocks `first_block` onward (from 1), so no two shapes in
/// the workbook share a number, however many notes a sheet has.
pub(crate) fn vml_xml(notes: &[NoteRec], first_block: usize) -> Vec<u8> {
    let blocks: Vec<String> = (first_block..first_block + vml_blocks(notes)).map(|b| b.to_string()).collect();
    let mut out = format!(
        "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"{}\"/></o:shapelayout><v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>",
        blocks.join(",")
    );
    for (k, n) in notes.iter().enumerate() {
        let (w, h) = (n.note.width, n.note.height);
        // Where the box sits: one column right of the cell, level with it, assuming default
        // column widths (64 px) and row heights (20 px).
        let left_col = (u32::from(n.col) + 1).min(u32::from(MAX_COL));
        let total_w = 15 + w;
        let right_col = (left_col + total_w / 64).min(u32::from(MAX_COL));
        let top_row = n.row.saturating_sub(1);
        let top_off = if n.row == 0 { 2 } else { 10 };
        let total_h = top_off + h;
        let bottom_row = top_row + total_h / 20;
        out.push_str(&format!(
            "<v:shape id=\"_x0000_s{id}\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:{ml}pt;margin-top:{mt}pt;width:{wp}pt;height:{hp}pt;z-index:{z};visibility:hidden\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\"><v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"></div></v:textbox><x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{left_col}, 15, {top_row}, {top_off}, {right_col}, {rcoff}, {bottom_row}, {boff}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{col}</x:Column></x:ClientData></v:shape>",
            id = (first_block + k / 1024) * 1024 + k % 1024 + 1,
            ml = left_col * 48,
            mt = n.row * 15,
            wp = f64::from(w) * 0.75,
            hp = f64::from(h) * 0.75,
            z = k + 1,
            rcoff = total_w % 64,
            boff = total_h % 20,
            row = n.row,
            col = n.col,
        ));
    }
    out.push_str("</xml>");
    out.into_bytes()
}

// ---------------------------------------------------------------------------------------------
// Rich text
// ---------------------------------------------------------------------------------------------

/// One piece of a rich-text cell: its text and, if it has one, its own font.
pub(crate) type Run = (String, Option<Format>);

/// The `<si>` content of a rich shared string: `<r>` runs with their fonts.
pub(crate) fn rich_si_into(out: &mut Vec<u8>, runs: &[Run]) {
    out.extend_from_slice(b"<si>");
    for (text, format) in runs {
        out.extend_from_slice(b"<r>");
        if let Some(f) = format {
            out.extend_from_slice(run_properties_xml(f).as_bytes());
        }
        out.extend_from_slice(b"<t xml:space=\"preserve\">");
        escape_into(out, text);
        out.extend_from_slice(b"</t></r>");
    }
    out.extend_from_slice(b"</si>");
}

// ---------------------------------------------------------------------------------------------
// Autofilter
// ---------------------------------------------------------------------------------------------

/// `'Sheet name'!$A$1:$C$9`, the form of the hidden `_xlnm._FilterDatabase` name Excel keeps.
pub(crate) fn filter_reference(sheet: &str, area: &Area) -> String {
    format!(
        "'{}'!${}${}:${}${}",
        sheet.replace('\'', "''"),
        col_name(area.first_col),
        area.first_row + 1,
        col_name(area.last_col),
        area.last_row + 1
    )
}

// ---------------------------------------------------------------------------------------------
// Worksheet methods
// ---------------------------------------------------------------------------------------------

impl Worksheet {
    /// Writes a link into a cell. The cell shows the link's text (the address if none was given).
    /// With no `format`, the cell looks like a link in Excel: blue and underlined. Excel allows
    /// addresses up to 2,079 characters; longer gives [`Error::Invalid`].
    ///
    /// ```
    /// use excel::write::{Hyperlink, Workbook};
    /// let mut book = Workbook::new();
    /// let id = book.add_sheet("Links")?;
    /// let sheet = book.sheet(id);
    /// sheet.hyperlink(0, 0, Hyperlink::url("https://example.com").text("Example"), None)?;
    /// sheet.hyperlink(1, 0, Hyperlink::internal("Links!A1"), None)?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn hyperlink(&mut self, row: u32, col: u16, link: Hyperlink, format: Option<FormatId>) -> Result<&mut Self> {
        let address = link.address();
        let (limit, what) = match link.target {
            Target::External(_) => (MAX_URL, "link address"),
            Target::Internal(_) => (MAX_LOCATION, "link location"),
        };
        if address.is_empty() {
            return Err(Error::Invalid(format!("the {what} is empty")));
        }
        if address.chars().count() > limit {
            return Err(Error::Invalid(format!("a {what} over {limit} characters, which Excel cannot store")));
        }
        // Excel drops (and repairs the file for) links past this many on one sheet.
        if self.links.len() >= MAX_LINKS {
            return Err(Error::Invalid(format!("more than {MAX_LINKS} links on one sheet, which Excel cannot store")));
        }
        let shown = link.text.clone().unwrap_or_else(|| address.to_string());
        let default_style = format.is_none();
        self.write(row, col, shown.as_str(), Some(format.unwrap_or(FormatId(LINK_STYLE))))?;
        let cell = self.cells.len() - 1;
        self.links.push(LinkRec { row, col, cell, link, default_style });
        Ok(self)
    }

    /// Puts a note on a cell. A second note on the same cell replaces the first. Notes stay hidden
    /// until the pointer rests on the cell, as in Excel.
    pub fn note(&mut self, row: u32, col: u16, note: Note) -> Result<&mut Self> {
        super::sheet::check(row, col)?;
        if too_long(&note.text, MAX_TEXT) {
            return Err(Error::Invalid("a note over 32,767 characters".into()));
        }
        self.notes.push(NoteRec { row, col, note });
        Ok(self)
    }

    /// Adds filter buttons to the first row of a plain range (Data › Filter). Tables have their own
    /// filter; use this for a range that is not a table. A sheet has one; calling it again replaces
    /// the range. A range that overlaps a table fails when the workbook is saved.
    pub fn autofilter(&mut self, area: Area) -> &mut Self {
        self.filter = Some(area);
        self
    }

    /// Writes text whose pieces have different fonts. Each run is its text and, optionally, the
    /// [`Format`] whose font (bold, italic, underline, strikeout, colour, size, name) it takes;
    /// a run with `None` is in Excel's default font. `format` is the cell's own format.
    ///
    /// ```
    /// use excel::write::{Format, Workbook};
    /// let mut book = Workbook::new();
    /// let id = book.add_sheet("Totals")?;
    /// let bold = Format::new().bold();
    /// book.sheet(id).write_rich(0, 0, &[("Total: ", Some(&bold)), ("R 1,200", None)], None)?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn write_rich(&mut self, row: u32, col: u16, runs: &[(&str, Option<&Format>)], format: Option<FormatId>) -> Result<&mut Self> {
        let total: usize = runs.iter().map(|(t, _)| t.encode_utf16().count()).sum();
        if total > MAX_TEXT {
            return Err(Error::Invalid("text over 32,767 characters".into()));
        }
        let data = if total == 0 {
            Data::Blank
        } else {
            self.rich.push(runs.iter().filter(|(t, _)| !t.is_empty()).map(|(t, f)| ((*t).to_string(), f.cloned())).collect());
            Data::Rich(self.rich.len() as u32 - 1)
        };
        self.push(row, col, format, data)?;
        Ok(self)
    }

    /// Refuses merges that overlap each other or a table, and validations whose texts are longer than
    /// Excel allows.
    fn finish_merges_and_validations(&mut self) -> Result<()> {
        if !self.merges.is_empty() {
            let mut sorted: Vec<Area> = self.merges.clone();
            sorted.sort_by_key(|m| (m.first_row, m.first_col));
            // Merges that reach down to the row being looked at.
            let mut active: Vec<Area> = Vec::new();
            for m in sorted {
                if m.first_row > m.last_row || m.first_col > m.last_col || m.last_row > MAX_ROW || m.last_col > MAX_COL {
                    return Err(Error::Invalid(format!(
                        "the merge {} on {} is back to front or past Excel's last cell",
                        m.name(),
                        self.name
                    )));
                }
                active.retain(|a| a.last_row >= m.first_row);
                if let Some(a) = active.iter().find(|a| a.first_col <= m.last_col && m.first_col <= a.last_col) {
                    return Err(Error::Invalid(format!("the merges {} and {} on {} overlap", a.name(), m.name(), self.name)));
                }
                if let Some(t) = self.tables.iter().find(|t| {
                    let a = &t.area;
                    m.first_row <= a.last_row && a.first_row <= m.last_row && m.first_col <= a.last_col && a.first_col <= m.last_col
                }) {
                    return Err(Error::Invalid(format!("the merge {} on {} overlaps table {}", m.name(), self.name, t.name)));
                }
                active.push(m);
            }
        }
        for v in &self.validations {
            v.check()?;
        }
        Ok(())
    }

    /// Settles the lists these features keep before saving: one link and one note per cell (the
    /// last wins, in cell order), and no filter over a table.
    pub(crate) fn finish_features(&mut self) -> Result<()> {
        if let Some(f) = self.filter {
            for t in &self.tables {
                let a = &t.area;
                if f.first_row <= a.last_row && a.first_row <= f.last_row && f.first_col <= a.last_col && a.first_col <= f.last_col {
                    return Err(Error::Invalid(format!("the filter on {} overlaps table {}, which has its own filter", self.name, t.name)));
                }
            }
        }
        self.finish_merges_and_validations()?;
        if self.links.len() > 1 {
            // Stable, so of two links on a cell the later one stays last.
            self.links.sort_by_key(|l| (l.row, l.col));
            let mut kept: Vec<LinkRec> = Vec::with_capacity(self.links.len());
            for l in self.links.drain(..) {
                match kept.last_mut() {
                    Some(last) if last.row == l.row && last.col == l.col => *last = l,
                    _ => kept.push(l),
                }
            }
            self.links = kept;
        }
        if self.notes.len() > 1 {
            self.notes.sort_by_key(|n| (n.row, n.col));
            let mut kept: Vec<NoteRec> = Vec::with_capacity(self.notes.len());
            for n in self.notes.drain(..) {
                match kept.last_mut() {
                    Some(last) if last.row == n.row && last.col == n.col => *last = n,
                    _ => kept.push(n),
                }
            }
            self.notes = kept;
        }
        Ok(())
    }
}
