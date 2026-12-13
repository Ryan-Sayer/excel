//! Cell formats and the style sheet they become: [`Format`] describes how a cell looks, and
//! [`Workbook::add_format`](super::Workbook::add_format) turns it into a [`FormatId`] cells use.

use std::collections::HashMap;

use crate::error::{Error, Result};
use crate::escape::escape_plain_into;

/// An RGB colour, held as `0xRRGGBB`.
///
/// ```
/// use excel::write::Color;
///
/// assert_eq!(Color::rgb(0x1F3864), Color::hex("#1F3864"));
/// assert_eq!(Color::hex("ffffff"), Color::WHITE);
/// assert_eq!(Color::hex("not a colour"), Color::BLACK);
/// ```
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Color(pub u32);

impl Color {
    /// From `0xRRGGBB`. Anything above the low 24 bits is dropped.
    pub const fn rgb(rgb: u32) -> Self {
        Color(rgb & 0xFF_FFFF)
    }

    /// From `"#1F3864"` or `"1F3864"` (six hex digits, any case). Anything it cannot read, including
    /// the three-digit form `#FFF`, comes out wrong or black rather than as an error, so check
    /// colours you take from users.
    pub fn hex(text: &str) -> Self {
        Color(u32::from_str_radix(text.trim_start_matches('#'), 16).unwrap_or(0) & 0xFF_FFFF)
    }

    /// White.
    pub const WHITE: Color = Color(0xFF_FFFF);
    /// Black.
    pub const BLACK: Color = Color(0);

    pub(crate) fn argb(&self) -> String {
        format!("FF{:06X}", self.0)
    }
}

/// Horizontal alignment, for [`Format::align`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Align {
    /// Against the left edge of the cell.
    Left,
    /// Centred in the cell.
    Center,
    /// Against the right edge of the cell.
    Right,
    /// Repeat the cell's text to fill its width.
    Fill,
    /// Spread lines of wrapped text to fill the width, as in a justified paragraph.
    Justify,
    /// Centred across the selected cells, without merging them (Excel's "Center Across Selection").
    CenterAcross,
}

/// Vertical alignment, for [`Format::valign`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum VAlign {
    /// Against the top of the cell.
    Top,
    /// Centred between the top and bottom.
    Center,
    /// Against the bottom of the cell (Excel's default).
    Bottom,
}

/// Border line styles, for [`Format::border`] and the one-side methods such as [`Format::border_bottom`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum BorderStyle {
    /// A thin continuous line.
    Thin,
    /// A medium continuous line.
    Medium,
    /// A thick continuous line.
    Thick,
    /// A dashed line.
    Dashed,
    /// A dotted line.
    Dotted,
    /// A double line.
    Double,
    /// The thinnest line Excel draws.
    Hair,
}

impl BorderStyle {
    fn name(self) -> &'static str {
        match self {
            BorderStyle::Thin => "thin",
            BorderStyle::Medium => "medium",
            BorderStyle::Thick => "thick",
            BorderStyle::Dashed => "dashed",
            BorderStyle::Dotted => "dotted",
            BorderStyle::Double => "double",
            BorderStyle::Hair => "hair",
        }
    }
}

/// How a cell looks: font, fill, number format, alignment and border. Build one with the methods,
/// register it with [`super::Workbook::add_format`], and use the [`FormatId`] it gives back.
///
/// Each method takes `self` and gives it back, so they chain. A `Format` you do not register does
/// nothing; the same format registered twice gives the same id. Two formats are equal when they set the
/// same things, so they are cheap to compare and to keep in a table.
///
/// ```
/// use excel::write::{Color, Format, Workbook};
///
/// let money = Format::new().num_format("#,##0.00;[Red]-#,##0.00");
/// let heading = Format::new().bold().font_color(Color::WHITE).fill(Color::hex("#1F3864"));
///
/// let mut book = Workbook::new();
/// let money = book.add_format(money);
/// let heading = book.add_format(heading);
/// let id = book.add_sheet("Data")?;
/// book.sheet(id).write(0, 0, "Total", Some(heading))?.write(1, 0, 1234.5, Some(money))?;
/// # Ok::<(), excel::Error>(())
/// ```
///
/// Formats are also used for [conditional formatting](super::Worksheet::conditional_format), for the
/// fonts of [rich text](super::Worksheet::write_rich) and for
/// [table columns](super::TableColumn::format). Only some parts of a format apply in each place; the
/// [writing chapter](crate::guide::writing) says which.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct Format {
    pub(crate) font_name: Option<String>,
    /// Point size in hundredths.
    pub(crate) font_size: Option<u32>,
    pub(crate) bold: bool,
    pub(crate) italic: bool,
    pub(crate) underline: bool,
    pub(crate) strike: bool,
    pub(crate) font_color: Option<Color>,
    pub(crate) fill: Option<Color>,
    pub(crate) num_format: Option<String>,
    pub(crate) align: Option<Align>,
    pub(crate) valign: Option<VAlign>,
    pub(crate) wrap: bool,
    pub(crate) indent: u8,
    pub(crate) border: Option<(BorderStyle, Option<Color>)>,
    pub(crate) border_bottom: Option<(BorderStyle, Option<Color>)>,
    pub(crate) border_left: Option<(BorderStyle, Option<Color>)>,
    pub(crate) border_right: Option<(BorderStyle, Option<Color>)>,
    pub(crate) border_top: Option<(BorderStyle, Option<Color>)>,
    pub(crate) unlocked: bool,
}

/// One edge of a cell's border: its line style and colour (`None` is automatic).
pub(crate) type Edge = Option<(BorderStyle, Option<Color>)>;

impl Format {
    /// The default look (Calibri 11, General, no fill or border). The same as `Format::default()`.
    pub fn new() -> Self {
        Format::default()
    }

    /// The typeface, such as `"Arial"`. It must be 1 to 31 characters, or saving fails with
    /// [`Error::Invalid`]. The default is Calibri.
    pub fn font(mut self, name: &str) -> Self {
        self.font_name = Some(name.to_string());
        self
    }
    /// The font size in points. Excel takes 1 to 409; anything outside is brought in line, and a size
    /// that is not a number is ignored. The default is 11.
    pub fn font_size(mut self, points: f64) -> Self {
        if points.is_finite() {
            self.font_size = Some((points.clamp(1.0, 409.0) * 100.0).round() as u32);
        }
        self
    }
    /// Bold text.
    pub fn bold(mut self) -> Self {
        self.bold = true;
        self
    }
    /// Italic text.
    pub fn italic(mut self) -> Self {
        self.italic = true;
        self
    }
    /// Underlined text (a single underline).
    pub fn underline(mut self) -> Self {
        self.underline = true;
        self
    }
    /// Text with a line through it.
    pub fn strikeout(mut self) -> Self {
        self.strike = true;
        self
    }
    /// The text colour.
    pub fn font_color(mut self, color: Color) -> Self {
        self.font_color = Some(color);
        self
    }
    /// A solid background colour. There are no patterns or gradients.
    pub fn fill(mut self, color: Color) -> Self {
        self.fill = Some(color);
        self
    }
    /// A number format code, such as `#,##0.00`, `0%` or `dd mmm yyyy`. The ones Excel has built in are
    /// stored by number and anything else as a custom format. The code is not checked, only its length
    /// (at most 255 characters, or saving fails with [`Error::Invalid`]). A format code is how a date
    /// shows as a date: give date cells one.
    pub fn num_format(mut self, code: &str) -> Self {
        self.num_format = Some(code.to_string());
        self
    }
    /// Horizontal alignment: left, centre, right, fill, justify or centre across selection.
    pub fn align(mut self, align: Align) -> Self {
        self.align = Some(align);
        self
    }
    /// Vertical alignment: top, centre or bottom.
    pub fn valign(mut self, valign: VAlign) -> Self {
        self.valign = Some(valign);
        self
    }
    /// Leave the cell open to typing when its sheet is [protected](super::Worksheet::protect): a
    /// box to fill in, or a dropdown to choose from, on a sheet that is otherwise locked.
    pub fn unlocked(mut self) -> Self {
        self.unlocked = true;
        self
    }
    /// Wrap long text onto more lines instead of running it past the cell.
    pub fn wrap(mut self) -> Self {
        self.wrap = true;
        self
    }
    /// Indent the text by `level` steps from the cell's edge (as Excel's Increase Indent button).
    pub fn indent(mut self, level: u8) -> Self {
        self.indent = level;
        self
    }
    /// The same border on all four sides, in a line `style` and, if given, a colour (`None` is
    /// automatic, which is black).
    pub fn border(mut self, style: BorderStyle, color: Option<Color>) -> Self {
        self.border = Some((style, color));
        self
    }
    /// A border on the bottom edge, such as a double line under a heading. When a [`border`](Format::border)
    /// is set too, this takes the place of it on the bottom edge only.
    pub fn border_bottom(mut self, style: BorderStyle, color: Option<Color>) -> Self {
        self.border_bottom = Some((style, color));
        self
    }
    /// A border on the top edge, such as a heavier rule above a total. Like
    /// [`border_bottom`](Format::border_bottom), it takes the place of a [`border`](Format::border) on
    /// that edge only.
    pub fn border_top(mut self, style: BorderStyle, color: Option<Color>) -> Self {
        self.border_top = Some((style, color));
        self
    }
    /// A border on the left edge, such as the outer line of a boxed table.
    pub fn border_left(mut self, style: BorderStyle, color: Option<Color>) -> Self {
        self.border_left = Some((style, color));
        self
    }
    /// A border on the right edge, such as the outer line of a boxed table.
    pub fn border_right(mut self, style: BorderStyle, color: Option<Color>) -> Self {
        self.border_right = Some((style, color));
        self
    }

    /// The four edges as drawn: left, right, top, bottom. A one-side border wins over
    /// [`border`](Format::border) on its own edge.
    pub(crate) fn edges(&self) -> [Edge; 4] {
        [
            self.border_left.or(self.border),
            self.border_right.or(self.border),
            self.border_top.or(self.border),
            self.border_bottom.or(self.border),
        ]
    }

    /// Whether any edge has a border.
    pub(crate) fn has_border(&self) -> bool {
        self.edges().iter().any(Option::is_some)
    }

    /// Lays `other` over this one and gives the result: anything `other` sets wins, and bold, italic,
    /// underline, strikeout and wrap stay on if either has them. Use it to build "money, but bold" from
    /// two parts.
    ///
    /// ```
    /// use excel::write::Format;
    ///
    /// let money = Format::new().num_format("#,##0.00");
    /// let bold = Format::new().bold();
    /// assert_eq!(money.merged_with(&bold), Format::new().num_format("#,##0.00").bold());
    /// ```
    pub fn merged_with(&self, other: &Format) -> Format {
        Format {
            font_name: other.font_name.clone().or_else(|| self.font_name.clone()),
            font_size: other.font_size.or(self.font_size),
            bold: self.bold || other.bold,
            italic: self.italic || other.italic,
            underline: self.underline || other.underline,
            strike: self.strike || other.strike,
            font_color: other.font_color.or(self.font_color),
            fill: other.fill.or(self.fill),
            num_format: other.num_format.clone().or_else(|| self.num_format.clone()),
            align: other.align.or(self.align),
            valign: other.valign.or(self.valign),
            wrap: self.wrap || other.wrap,
            unlocked: self.unlocked || other.unlocked,
            indent: other.indent.max(self.indent),
            border: other.border.or(self.border),
            border_bottom: other.border_bottom.or(self.border_bottom),
            border_left: other.border_left.or(self.border_left),
            border_right: other.border_right.or(self.border_right),
            border_top: other.border_top.or(self.border_top),
        }
    }
}

/// A registered format, given by [`Workbook::add_format`](super::Workbook::add_format): the cell
/// style number in the file. Pass it as the `format` argument when writing cells. It only means
/// something in the workbook that made it, and `FormatId::default()` is the default look.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct FormatId(pub(crate) u32);

const DEFAULT_FONT: &str = "Calibri";

pub(super) fn builtin_num_format(code: &str) -> Option<u32> {
    Some(match code {
        "General" => 0,
        "0" => 1,
        "0.00" => 2,
        "#,##0" => 3,
        "#,##0.00" => 4,
        "0%" => 9,
        "0.00%" => 10,
        "0.00E+00" => 11,
        "# ?/?" => 12,
        "# ??/??" => 13,
        "mm-dd-yy" => 14,
        "d-mmm-yy" => 15,
        "d-mmm" => 16,
        "mmm-yy" => 17,
        "h:mm AM/PM" => 18,
        "h:mm:ss AM/PM" => 19,
        "h:mm" => 20,
        "h:mm:ss" => 21,
        "m/d/yy h:mm" => 22,
        "@" => 49,
        _ => return None,
    })
}

/// Every format the workbook uses, deduplicated into the tables styles.xml holds.
pub(crate) struct Styles {
    pub(super) formats: Vec<Format>,
    by_format: HashMap<Format, u32>,
}

impl Styles {
    pub fn new() -> Self {
        let mut s = Styles { formats: Vec::new(), by_format: HashMap::new() };
        s.add(Format::default());
        s
    }

    pub fn add(&mut self, format: Format) -> FormatId {
        if let Some(&id) = self.by_format.get(&format) {
            return FormatId(id);
        }
        let id = self.formats.len() as u32;
        self.by_format.insert(format.clone(), id);
        self.formats.push(format);
        FormatId(id)
    }

    pub fn get(&self, id: FormatId) -> &Format {
        &self.formats[id.0 as usize]
    }

    /// Whether a cell style shows its number as a date or time.
    pub fn is_date(&self, style: u32) -> bool {
        self.formats.get(style as usize).and_then(|f| f.num_format.as_deref()).is_some_and(crate::read::code_is_date)
    }

    /// Excel repairs a file whose font name is empty or over 31 characters or whose number format is
    /// over 255.
    pub fn check(&self) -> Result<()> {
        for f in &self.formats {
            if let Some(name) = &f.font_name
                && (name.is_empty() || name.encode_utf16().count() > 31)
            {
                return Err(Error::Invalid(format!("{name:?} cannot be a font name (1 to 31 characters)")));
            }
            if let Some(code) = &f.num_format
                && code.encode_utf16().count() > 255
            {
                return Err(Error::Invalid("a number format over 255 characters".into()));
            }
        }
        Ok(())
    }

    /// styles.xml, with `dxfs` (differential formats for conditional formats and table columns) in order.
    pub fn xml(&self, dxfs: &[Format]) -> Vec<u8> {
        let mut num_fmts: Vec<(u32, String)> = Vec::new();
        let num_id = |code: &Option<String>, num_fmts: &mut Vec<(u32, String)>| -> u32 {
            let Some(code) = code else { return 0 };
            if let Some(id) = builtin_num_format(code) {
                return id;
            }
            if let Some((id, _)) = num_fmts.iter().find(|(_, c)| c == code) {
                return *id;
            }
            let id = 164 + num_fmts.len() as u32;
            num_fmts.push((id, code.clone()));
            id
        };
        let mut fonts: Vec<Vec<u8>> = Vec::new();
        let mut fills: Vec<Vec<u8>> = vec![
            b"<fill><patternFill patternType=\"none\"/></fill>".to_vec(),
            b"<fill><patternFill patternType=\"gray125\"/></fill>".to_vec(),
        ];
        let mut borders: Vec<Vec<u8>> = vec![b"<border><left/><right/><top/><bottom/><diagonal/></border>".to_vec()];
        let mut xfs: Vec<u8> = Vec::new();
        fn index_of(list: &mut Vec<Vec<u8>>, item: Vec<u8>) -> usize {
            match list.iter().position(|x| *x == item) {
                Some(i) => i,
                None => {
                    list.push(item);
                    list.len() - 1
                }
            }
        }
        for f in &self.formats {
            let font = index_of(&mut fonts, font_xml(f, false));
            let fill = match f.fill {
                Some(c) => index_of(
                    &mut fills,
                    format!(
                        "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"{}\"/><bgColor indexed=\"64\"/></patternFill></fill>",
                        c.argb()
                    )
                    .into_bytes(),
                ),
                None => 0,
            };
            let border = match border_xml(f) {
                Some(b) => index_of(&mut borders, b),
                None => 0,
            };
            let num = num_id(&f.num_format, &mut num_fmts);
            let mut xf = format!("<xf numFmtId=\"{num}\" fontId=\"{font}\" fillId=\"{fill}\" borderId=\"{border}\" xfId=\"0\"");
            if num != 0 {
                xf.push_str(" applyNumberFormat=\"1\"");
            }
            if font != 0 {
                xf.push_str(" applyFont=\"1\"");
            }
            if fill != 0 {
                xf.push_str(" applyFill=\"1\"");
            }
            if border != 0 {
                xf.push_str(" applyBorder=\"1\"");
            }
            let align = alignment_xml(f);
            if align.is_some() {
                xf.push_str(" applyAlignment=\"1\"");
            }
            if f.unlocked {
                xf.push_str(" applyProtection=\"1\"");
            }
            if align.is_none() && !f.unlocked {
                xf.push_str("/>");
            } else {
                xf.push('>');
                if let Some(a) = align {
                    xf.push_str(&a);
                }
                if f.unlocked {
                    xf.push_str("<protection locked=\"0\"/>");
                }
                xf.push_str("</xf>");
            }
            xfs.extend_from_slice(xf.as_bytes());
        }
        let mut dxf_xml: Vec<u8> = Vec::new();
        for d in dxfs {
            dxf_xml.extend_from_slice(b"<dxf>");
            let font = font_xml(d, true);
            if font != b"<font></font>" {
                dxf_xml.extend_from_slice(&font);
            }
            if let Some(code) = &d.num_format {
                let id = num_id(&d.num_format, &mut num_fmts);
                let mut esc = Vec::new();
                escape_plain_into(&mut esc, code);
                dxf_xml.extend_from_slice(format!("<numFmt numFmtId=\"{id}\" formatCode=\"").as_bytes());
                dxf_xml.extend_from_slice(&esc);
                dxf_xml.extend_from_slice(b"\"/>");
            }
            if let Some(c) = d.fill {
                dxf_xml.extend_from_slice(format!("<fill><patternFill><bgColor rgb=\"{}\"/></patternFill></fill>", c.argb()).as_bytes());
            }
            if let Some(a) = alignment_xml(d) {
                dxf_xml.extend_from_slice(a.as_bytes());
            }
            if let Some(b) = border_xml(d) {
                dxf_xml.extend_from_slice(&b);
            }
            dxf_xml.extend_from_slice(b"</dxf>");
        }

        let mut out = Vec::with_capacity(4096);
        out.extend_from_slice(
            b"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
        );
        if !num_fmts.is_empty() {
            out.extend_from_slice(format!("<numFmts count=\"{}\">", num_fmts.len()).as_bytes());
            for (id, code) in &num_fmts {
                out.extend_from_slice(format!("<numFmt numFmtId=\"{id}\" formatCode=\"").as_bytes());
                escape_plain_into(&mut out, code);
                out.extend_from_slice(b"\"/>");
            }
            out.extend_from_slice(b"</numFmts>");
        }
        for (tag, list) in [("fonts", &fonts), ("fills", &fills), ("borders", &borders)] {
            out.extend_from_slice(format!("<{tag} count=\"{}\">", list.len()).as_bytes());
            for item in list {
                out.extend_from_slice(item);
            }
            out.extend_from_slice(format!("</{tag}>").as_bytes());
        }
        out.extend_from_slice(b"<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>");
        out.extend_from_slice(format!("<cellXfs count=\"{}\">", self.formats.len()).as_bytes());
        out.extend_from_slice(&xfs);
        out.extend_from_slice(b"</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>");
        out.extend_from_slice(format!("<dxfs count=\"{}\">", dxfs.len()).as_bytes());
        out.extend_from_slice(&dxf_xml);
        out.extend_from_slice(b"</dxfs><tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium9\" defaultPivotStyle=\"PivotStyleLight16\"/></styleSheet>");
        out
    }
}

fn font_xml(f: &Format, dxf: bool) -> Vec<u8> {
    let mut s = String::from("<font>");
    if f.bold {
        s.push_str("<b/>");
    }
    if f.italic {
        s.push_str("<i/>");
    }
    if f.strike {
        s.push_str("<strike/>");
    }
    if f.underline {
        s.push_str("<u/>");
    }
    if dxf {
        // A differential font sets only what differs.
        if let Some(c) = f.font_color {
            s.push_str(&format!("<color rgb=\"{}\"/>", c.argb()));
        }
    } else {
        let size = f.font_size.unwrap_or(1100);
        if size.is_multiple_of(100) {
            s.push_str(&format!("<sz val=\"{}\"/>", size / 100));
        } else {
            s.push_str(&format!("<sz val=\"{}\"/>", size as f64 / 100.0));
        }
        match f.font_color {
            Some(c) => s.push_str(&format!("<color rgb=\"{}\"/>", c.argb())),
            None => s.push_str("<color theme=\"1\"/>"),
        }
        let name = f.font_name.as_deref().unwrap_or(DEFAULT_FONT);
        s.push_str("<name val=\"");
        s.push_str(&crate::escape::escape(name));
        s.push_str("\"/><family val=\"2\"/>");
        if name == DEFAULT_FONT {
            s.push_str("<scheme val=\"minor\"/>");
        }
    }
    s.push_str("</font>");
    s.into_bytes()
}

/// The `<rPr>` of one run of rich text: the font of a format, in the order Excel writes it.
pub(crate) fn run_properties_xml(f: &Format) -> String {
    let mut s = String::from("<rPr>");
    if f.bold {
        s.push_str("<b/>");
    }
    if f.italic {
        s.push_str("<i/>");
    }
    if f.strike {
        s.push_str("<strike/>");
    }
    if f.underline {
        s.push_str("<u/>");
    }
    let size = f.font_size.unwrap_or(1100);
    if size.is_multiple_of(100) {
        s.push_str(&format!("<sz val=\"{}\"/>", size / 100));
    } else {
        s.push_str(&format!("<sz val=\"{}\"/>", size as f64 / 100.0));
    }
    match f.font_color {
        Some(c) => s.push_str(&format!("<color rgb=\"{}\"/>", c.argb())),
        None => s.push_str("<color theme=\"1\"/>"),
    }
    let name = f.font_name.as_deref().unwrap_or(DEFAULT_FONT);
    s.push_str("<rFont val=\"");
    s.push_str(&crate::escape::escape(name));
    s.push_str("\"/><family val=\"2\"/>");
    if name == DEFAULT_FONT {
        s.push_str("<scheme val=\"minor\"/>");
    }
    s.push_str("</rPr>");
    s
}

fn border_xml(f: &Format) -> Option<Vec<u8>> {
    if !f.has_border() {
        return None;
    }
    let side = |name: &str, b: Edge| match b {
        Some((style, color)) => match color {
            Some(c) => format!("<{name} style=\"{}\"><color rgb=\"{}\"/></{name}>", style.name(), c.argb()),
            None => format!("<{name} style=\"{}\"><color auto=\"1\"/></{name}>", style.name()),
        },
        None => format!("<{name}/>"),
    };
    let [left, right, top, bottom] = f.edges();
    Some(
        format!("<border>{}{}{}{}<diagonal/></border>", side("left", left), side("right", right), side("top", top), side("bottom", bottom))
            .into_bytes(),
    )
}

fn alignment_xml(f: &Format) -> Option<String> {
    if f.align.is_none() && f.valign.is_none() && !f.wrap && f.indent == 0 {
        return None;
    }
    let mut s = String::from("<alignment");
    if let Some(a) = f.align {
        let name = match a {
            Align::Left => "left",
            Align::Center => "center",
            Align::Right => "right",
            Align::Fill => "fill",
            Align::Justify => "justify",
            Align::CenterAcross => "centerContinuous",
        };
        s.push_str(&format!(" horizontal=\"{name}\""));
    }
    if let Some(v) = f.valign {
        let name = match v {
            VAlign::Top => "top",
            VAlign::Center => "center",
            VAlign::Bottom => "bottom",
        };
        s.push_str(&format!(" vertical=\"{name}\""));
    }
    if f.indent > 0 {
        s.push_str(&format!(" indent=\"{}\"", f.indent));
    }
    if f.wrap {
        s.push_str(" wrapText=\"1\"");
    }
    s.push_str("/>");
    Some(s)
}
