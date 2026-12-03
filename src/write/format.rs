//! Cell formats and the style sheet they become.

use std::collections::HashMap;

use crate::error::{Error, Result};
use crate::escape::escape_plain_into;

/// An RGB colour.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Color(pub u32);

impl Color {
    /// From `0xRRGGBB`.
    pub const fn rgb(rgb: u32) -> Self {
        Color(rgb & 0xFF_FFFF)
    }

    /// From `"#1F3864"` or `"1F3864"`. Anything unreadable is black.
    pub fn hex(text: &str) -> Self {
        Color(u32::from_str_radix(text.trim_start_matches('#'), 16).unwrap_or(0) & 0xFF_FFFF)
    }

    /// White.
    pub const WHITE: Color = Color(0xFF_FFFF);
    /// Black.
    pub const BLACK: Color = Color(0);

    fn argb(&self) -> String {
        format!("FF{:06X}", self.0)
    }
}

/// Horizontal alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[allow(missing_docs)]
pub enum Align {
    Left,
    Center,
    Right,
    Fill,
    Justify,
    CenterAcross,
}

/// Vertical alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[allow(missing_docs)]
pub enum VAlign {
    Top,
    Center,
    Bottom,
}

/// Border line styles.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[allow(missing_docs)]
pub enum BorderStyle {
    Thin,
    Medium,
    Thick,
    Dashed,
    Dotted,
    Double,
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
/// ```
/// use excel::write::{Color, Format};
/// let money = Format::new().num_format("#,##0.00;[Red]-#,##0.00");
/// let heading = Format::new().bold().font_color(Color::WHITE).fill(Color::hex("#1F3864"));
/// ```
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct Format {
    font_name: Option<String>,
    /// Point size in hundredths.
    font_size: Option<u32>,
    bold: bool,
    italic: bool,
    underline: bool,
    strike: bool,
    font_color: Option<Color>,
    fill: Option<Color>,
    num_format: Option<String>,
    align: Option<Align>,
    valign: Option<VAlign>,
    wrap: bool,
    indent: u8,
    border: Option<(BorderStyle, Option<Color>)>,
    border_bottom: Option<(BorderStyle, Option<Color>)>,
}

#[allow(missing_docs)]
impl Format {
    /// The default look (Calibri 11, General).
    pub fn new() -> Self {
        Format::default()
    }
    pub fn font(mut self, name: &str) -> Self {
        self.font_name = Some(name.to_string());
        self
    }
    /// Excel takes 1 to 409 points; anything outside is brought in line, and a size that is not a
    /// number is ignored.
    pub fn font_size(mut self, points: f64) -> Self {
        if points.is_finite() {
            self.font_size = Some((points.clamp(1.0, 409.0) * 100.0).round() as u32);
        }
        self
    }
    pub fn bold(mut self) -> Self {
        self.bold = true;
        self
    }
    pub fn italic(mut self) -> Self {
        self.italic = true;
        self
    }
    pub fn underline(mut self) -> Self {
        self.underline = true;
        self
    }
    pub fn strikeout(mut self) -> Self {
        self.strike = true;
        self
    }
    pub fn font_color(mut self, color: Color) -> Self {
        self.font_color = Some(color);
        self
    }
    /// A solid background colour.
    pub fn fill(mut self, color: Color) -> Self {
        self.fill = Some(color);
        self
    }
    /// A number format code, such as `#,##0.00`, `0%` or `dd mmm yyyy`.
    pub fn num_format(mut self, code: &str) -> Self {
        self.num_format = Some(code.to_string());
        self
    }
    pub fn align(mut self, align: Align) -> Self {
        self.align = Some(align);
        self
    }
    pub fn valign(mut self, valign: VAlign) -> Self {
        self.valign = Some(valign);
        self
    }
    pub fn wrap(mut self) -> Self {
        self.wrap = true;
        self
    }
    pub fn indent(mut self, level: u8) -> Self {
        self.indent = level;
        self
    }
    /// The same border on all four sides.
    pub fn border(mut self, style: BorderStyle, color: Option<Color>) -> Self {
        self.border = Some((style, color));
        self
    }
    pub fn border_bottom(mut self, style: BorderStyle, color: Option<Color>) -> Self {
        self.border_bottom = Some((style, color));
        self
    }

    /// Lays `other` over this one: anything `other` sets wins.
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
            indent: other.indent.max(self.indent),
            border: other.border.or(self.border),
            border_bottom: other.border_bottom.or(self.border_bottom),
        }
    }
}

/// A registered format: the cell style number in the file.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct FormatId(pub(crate) u32);

const DEFAULT_FONT: &str = "Calibri";

fn builtin_num_format(code: &str) -> Option<u32> {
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
    formats: Vec<Format>,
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
            if let Some(a) = align {
                xf.push_str(" applyAlignment=\"1\">");
                xf.push_str(&a);
                xf.push_str("</xf>");
            } else {
                xf.push_str("/>");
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
    if f.border.is_none() && f.border_bottom.is_none() {
        return None;
    }
    let side = |name: &str, b: Option<(BorderStyle, Option<Color>)>| match b {
        Some((style, color)) => match color {
            Some(c) => format!("<{name} style=\"{}\"><color rgb=\"{}\"/></{name}>", style.name(), c.argb()),
            None => format!("<{name} style=\"{}\"><color auto=\"1\"/></{name}>", style.name()),
        },
        None => format!("<{name}/>"),
    };
    Some(
        format!(
            "<border>{}{}{}{}<diagonal/></border>",
            side("left", f.border),
            side("right", f.border),
            side("top", f.border),
            side("bottom", f.border_bottom.or(f.border))
        )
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
