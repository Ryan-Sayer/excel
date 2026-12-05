//! Fonts, number formats, cell formats (XF) and the colour palette of an `.xls` workbook.

use std::collections::HashMap;

use super::records::{long_string, record, units_of};
use crate::error::{Error, Result};
use crate::write::format::{Format, Styles, builtin_num_format};
use crate::write::{Align, BorderStyle, Color, VAlign};

/// Excel 97–2003 holds at most 4,000 different cell formats...
const MAX_FORMATS: usize = 4_000;
/// ...about 500 fonts...
const MAX_FONTS: usize = 500;
/// ...and about 250 number formats of your own.
const MAX_NUMBER_FORMATS: usize = 250;

/// The first custom number format number.
const FIRST_CUSTOM_FORMAT: u16 = 164;
/// The cell formats before the first one of ours: 15 for styles, then the default cell format.
pub(super) const FIRST_XF: u32 = 15;

/// The colours of BIFF8's palette, from entry 8 (entries 0 to 7 are fixed).
const DEFAULT_PALETTE: [u32; 56] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000, 0x000080, 0x808000, 0x800080,
    0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF,
    0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF,
    0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300,
    0x993300, 0x993366, 0x333399, 0x333333,
];

/// The colour number for "automatic" fonts.
const FONT_AUTO: u16 = 0x7FFF;
/// The colour numbers for automatic borders, and for an unfilled cell's two colours.
const BORDER_AUTO: u16 = 0x40;
const FILL_FORE_AUTO: u16 = 0x40;
const FILL_BACK_AUTO: u16 = 0x41;

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
struct FontKey {
    name: String,
    /// Hundredths of a point.
    size: u32,
    bold: bool,
    italic: bool,
    underline: bool,
    strike: bool,
    color: u16,
}

/// The styles of the workbook, worked out and ready to write.
pub(super) struct Built {
    fonts: Vec<FontKey>,
    number_formats: Vec<(u16, String)>,
    /// The cell formats, one for each format of the workbook, in order.
    xfs: Vec<[u8; 20]>,
    /// The 56 colours of the palette, and whether they differ from Excel's own.
    palette: Vec<u32>,
    custom_palette: bool,
}

fn nearest(palette: &[u32], c: u32) -> usize {
    let d = |p: u32| {
        let (dr, dg, db) = (
            i64::from((p >> 16) & 255) - i64::from((c >> 16) & 255),
            i64::from((p >> 8) & 255) - i64::from((c >> 8) & 255),
            i64::from(p & 255) - i64::from(c & 255),
        );
        dr * dr + dg * dg + db * db
    };
    (0..palette.len()).min_by_key(|&i| d(palette[i])).unwrap_or(0)
}

/// Gives each colour a place in the palette: the ones that are already there stay, the others take
/// the places nobody asked for, and past 56 colours the rest use the nearest.
fn palette_for(colors: &[u32]) -> (Vec<u32>, HashMap<u32, u16>) {
    let mut palette = DEFAULT_PALETTE.to_vec();
    let mut map: HashMap<u32, u16> = HashMap::new();
    let mut claimed = [false; 56];
    let mut rest: Vec<u32> = Vec::new();
    for &c in colors {
        if map.contains_key(&c) || rest.contains(&c) {
            continue;
        }
        match DEFAULT_PALETTE.iter().position(|&p| p == c) {
            Some(i) => {
                claimed[i] = true;
                map.insert(c, 8 + i as u16);
            }
            None => rest.push(c),
        }
    }
    let mut free = (0..56).filter(|&i| !claimed[i]);
    let mut left: Vec<u32> = Vec::new();
    for c in rest {
        match free.next() {
            Some(i) => {
                palette[i] = c;
                map.insert(c, 8 + i as u16);
            }
            None => left.push(c),
        }
    }
    for c in left {
        map.insert(c, 8 + nearest(&palette, c) as u16);
    }
    (palette, map)
}

fn border_code(s: BorderStyle) -> u32 {
    match s {
        BorderStyle::Thin => 1,
        BorderStyle::Medium => 2,
        BorderStyle::Dashed => 3,
        BorderStyle::Dotted => 4,
        BorderStyle::Thick => 5,
        BorderStyle::Double => 6,
        BorderStyle::Hair => 7,
    }
}

impl Built {
    pub fn build(styles: &Styles) -> Result<Built> {
        let formats = &styles.formats;
        if formats.len() > MAX_FORMATS {
            return Err(Error::Unsupported(format!(
                "the workbook has {} different cell formats; Excel 97-2003 files hold {MAX_FORMATS}",
                formats.len()
            )));
        }
        // Colours, in order of first use.
        let mut colors: Vec<u32> = Vec::new();
        for f in formats {
            colors.extend(f.font_color.iter().map(|c| c.0));
            colors.extend(f.fill.iter().map(|c| c.0));
            for (_, c) in f.border.iter().chain(f.border_bottom.iter()) {
                colors.extend(c.iter().map(|c| c.0));
            }
        }
        let (palette, map) = palette_for(&colors);
        let custom_palette = palette != DEFAULT_PALETTE;
        let icv = |c: Color| map[&c.0];

        // Five fonts of the default look come first: Excel counts font 4 as missing, and its own
        // styles point at the early ones.
        let default_font =
            FontKey { name: "Calibri".into(), size: 1100, bold: false, italic: false, underline: false, strike: false, color: FONT_AUTO };
        let mut fonts: Vec<FontKey> = vec![default_font; 5];
        let mut number_formats: Vec<(u16, String)> = Vec::new();
        let mut xfs: Vec<[u8; 20]> = Vec::with_capacity(formats.len());
        for f in formats {
            let key = FontKey {
                name: f.font_name.clone().unwrap_or_else(|| "Calibri".into()),
                size: f.font_size.unwrap_or(1100),
                bold: f.bold,
                italic: f.italic,
                underline: f.underline,
                strike: f.strike,
                color: f.font_color.map_or(FONT_AUTO, icv),
            };
            let font_index = match fonts.iter().position(|k| *k == key) {
                Some(i) => i,
                None => {
                    fonts.push(key);
                    fonts.len() - 1
                }
            };
            let ifmt = match &f.num_format {
                None => 0,
                Some(code) => match builtin_num_format(code) {
                    Some(id) => id as u16,
                    None => match number_formats.iter().find(|(_, c)| c == code) {
                        Some((id, _)) => *id,
                        None => {
                            let id = FIRST_CUSTOM_FORMAT + number_formats.len() as u16;
                            number_formats.push((id, code.clone()));
                            id
                        }
                    },
                },
            };
            xfs.push(xf_bytes(f, font_id(font_index), ifmt, &icv)?);
        }
        if fonts.len() > MAX_FONTS {
            return Err(Error::Unsupported(format!(
                "the workbook has {} different fonts; Excel 97-2003 files hold {MAX_FONTS}",
                fonts.len() - 4
            )));
        }
        if number_formats.len() > MAX_NUMBER_FORMATS {
            return Err(Error::Unsupported(format!(
                "the workbook has {} number formats of its own; Excel 97-2003 files hold about {MAX_NUMBER_FORMATS}",
                number_formats.len()
            )));
        }
        Ok(Built { fonts, number_formats, xfs, palette, custom_palette })
    }

    /// FONT, FORMAT, XF, STYLE and PALETTE records, in the order Excel writes them.
    pub fn write(&self, out: &mut Vec<u8>) {
        for k in &self.fonts {
            let (units, wide) = units_of(&k.name);
            let mut d = Vec::with_capacity(16 + units.len() * 2);
            d.extend_from_slice(&((k.size / 5) as u16).to_le_bytes());
            d.extend_from_slice(&(u16::from(k.italic) * 2 + u16::from(k.strike) * 8).to_le_bytes());
            d.extend_from_slice(&k.color.to_le_bytes());
            d.extend_from_slice(&(if k.bold { 700u16 } else { 400 }).to_le_bytes());
            d.extend_from_slice(&0u16.to_le_bytes());
            d.extend_from_slice(&[u8::from(k.underline), 0, 0, 0, units.len() as u8, u8::from(wide)]);
            super::records::push_chars(&mut d, &units, wide);
            record(out, 0x0031, &d);
        }
        for (id, code) in &self.number_formats {
            let mut d = id.to_le_bytes().to_vec();
            d.extend_from_slice(&long_string(code));
            record(out, 0x041E, &d);
        }
        // 15 style formats, then the cell formats.
        let mut style_xf = [0u8; 20];
        style_xf[4..6].copy_from_slice(&0xFFF5u16.to_le_bytes());
        style_xf[6] = 0x20;
        style_xf[18..20].copy_from_slice(&(FILL_FORE_AUTO | FILL_BACK_AUTO << 7).to_le_bytes());
        for _ in 0..15 {
            record(out, 0x00E0, &style_xf);
        }
        // Format 0 of the workbook is the default look, which is the first cell format.
        for xf in &self.xfs {
            record(out, 0x00E0, xf);
        }
        // The Normal style.
        record(out, 0x0293, &[0x00, 0x80, 0x00, 0xFF]);
        if self.custom_palette {
            let mut d = (self.palette.len() as u16).to_le_bytes().to_vec();
            for c in &self.palette {
                d.extend_from_slice(&[(c >> 16) as u8, (c >> 8) as u8, *c as u8, 0]);
            }
            record(out, 0x0092, &d);
        }
    }
}

impl Built {
    /// The palette number of the colour nearest to `c`, which a tab colour records beside its RGB.
    pub fn palette_index(&self, c: Color) -> u8 {
        (8 + nearest(&self.palette, c.0)) as u8
    }
}

/// Font numbers skip 4.
fn font_id(index: usize) -> u16 {
    if index >= 4 { index as u16 + 1 } else { index as u16 }
}

/// One cell format record.
fn xf_bytes(f: &Format, font: u16, ifmt: u16, icv: &dyn Fn(Color) -> u16) -> Result<[u8; 20]> {
    let mut b = [0u8; 20];
    b[0..2].copy_from_slice(&font.to_le_bytes());
    b[2..4].copy_from_slice(&ifmt.to_le_bytes());
    b[4..6].copy_from_slice(&0x0001u16.to_le_bytes()); // locked, child of style 0
    let h = match f.align {
        None => 0,
        Some(Align::Left) => 1,
        Some(Align::Center) => 2,
        Some(Align::Right) => 3,
        Some(Align::Fill) => 4,
        Some(Align::Justify) => 5,
        Some(Align::CenterAcross) => 6,
    };
    let v = match f.valign {
        Some(VAlign::Top) => 0,
        Some(VAlign::Center) => 1,
        Some(VAlign::Bottom) | None => 2,
    };
    b[6] = h | u8::from(f.wrap) << 3 | v << 4;
    if f.indent > 15 {
        return Err(Error::Unsupported(format!("an indent of {}; Excel 97-2003 files go up to 15", f.indent)));
    }
    b[8] = f.indent;
    // Which attributes differ from the style, so the cell's own are used.
    let has_border = f.border.is_some() || f.border_bottom.is_some();
    let aligned = f.align.is_some() || f.valign.is_some() || f.wrap || f.indent > 0;
    let used = u8::from(ifmt != 0) << 2
        | u8::from(font != 0) << 3
        | u8::from(aligned) << 4
        | u8::from(has_border) << 5
        | u8::from(f.fill.is_some()) << 6;
    b[9] = used;
    // Borders: the line styles, then their colours.
    let side = |s: Option<(BorderStyle, Option<Color>)>| match s {
        Some((style, color)) => (border_code(style), color.map_or(BORDER_AUTO, icv)),
        None => (0, 0),
    };
    let (left, right, top) = (side(f.border), side(f.border), side(f.border));
    let bottom = side(f.border_bottom.or(f.border));
    let styles = left.0 | right.0 << 4 | top.0 << 8 | bottom.0 << 12;
    b[10..12].copy_from_slice(&(styles as u16).to_le_bytes());
    let colors_lr = u32::from(left.1) | u32::from(right.1) << 7;
    b[12..14].copy_from_slice(&(colors_lr as u16).to_le_bytes());
    let fill_pattern = u32::from(f.fill.is_some());
    let colors_tb = u32::from(top.1) | u32::from(bottom.1) << 7 | fill_pattern << 26;
    b[14..18].copy_from_slice(&colors_tb.to_le_bytes());
    let (fore, back) = match f.fill {
        Some(c) => (icv(c), FILL_BACK_AUTO),
        None => (FILL_FORE_AUTO, FILL_BACK_AUTO),
    };
    b[18..20].copy_from_slice(&(fore | back << 7).to_le_bytes());
    Ok(b)
}
