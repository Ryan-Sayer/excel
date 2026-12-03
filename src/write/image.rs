//! Pictures on a worksheet: make an [`Image`] from a PNG, JPEG or GIF and put it on a sheet with
//! [`Worksheet::insert_image`](super::Worksheet::insert_image).

use std::path::Path;

use crate::error::{Error, Result};

/// The picture formats the writer takes: PNG, JPEG and GIF. The format is worked out from the file's
/// own header when you make an [`Image`]; no method gives it back yet.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ImageFormat {
    /// PNG.
    Png,
    /// JPEG.
    Jpeg,
    /// GIF.
    Gif,
}

impl ImageFormat {
    /// The file extension the picture is stored under.
    pub(crate) fn extension(self) -> &'static str {
        match self {
            ImageFormat::Png => "png",
            ImageFormat::Jpeg => "jpeg",
            ImageFormat::Gif => "gif",
        }
    }

    pub(crate) fn content_type(self) -> &'static str {
        match self {
            ImageFormat::Png => "image/png",
            ImageFormat::Jpeg => "image/jpeg",
            ImageFormat::Gif => "image/gif",
        }
    }
}

/// A picture to put on a sheet with [`super::Worksheet::insert_image`]. The pixel size and, where
/// the file says, the resolution are read from the file header, so the picture comes out the size
/// Excel would give it if you inserted it by hand.
///
/// Only the header is read, never the pixels, and the file's bytes are stored in the workbook as they
/// are. The same bytes used twice are stored once.
///
/// ```
/// use excel::write::{Image, Workbook};
/// # let bytes = [b"GIF89a".as_slice(), &[200, 0, 100, 0]].concat(); // a made-up GIF header
///
/// let logo = Image::from_bytes(bytes)? // or Image::from_path("logo.png")?
///     .size(100, 50) // displayed size in pixels
///     .offset(4, 4)
///     .alt_text("Company logo");
/// assert_eq!((logo.pixel_width(), logo.pixel_height()), (200, 100));
///
/// let mut book = Workbook::new();
/// let id = book.add_sheet("Pictures")?;
/// book.sheet(id).insert_image(1, 1, logo);
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone)]
pub struct Image {
    pub(crate) data: Vec<u8>,
    pub(crate) format: ImageFormat,
    width: u32,
    height: u32,
    dpi_x: f64,
    dpi_y: f64,
    scale_x: f64,
    scale_y: f64,
    pub(crate) x_offset: u32,
    pub(crate) y_offset: u32,
    pub(crate) alt_text: Option<String>,
}

impl Image {
    /// A picture from PNG, JPEG or GIF bytes.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] if the bytes are not a readable PNG, JPEG or GIF (a cut-off header, a JPEG with
    /// no size before its pixels) or the picture has no pixels.
    pub fn from_bytes(data: impl Into<Vec<u8>>) -> Result<Self> {
        let data: Vec<u8> = data.into();
        let (format, width, height, dpi_x, dpi_y) = read_header(&data)?;
        if width == 0 || height == 0 {
            return Err(Error::Invalid("the picture has no pixels".into()));
        }
        Ok(Image {
            data,
            format,
            width,
            height,
            dpi_x: sane_dpi(dpi_x),
            dpi_y: sane_dpi(dpi_y),
            scale_x: 1.0,
            scale_y: 1.0,
            x_offset: 0,
            y_offset: 0,
            alt_text: None,
        })
    }

    /// A picture from a PNG, JPEG or GIF file.
    ///
    /// # Errors
    ///
    /// [`Error::Io`] if the file cannot be read, and those of [`from_bytes`](Image::from_bytes).
    pub fn from_path(path: impl AsRef<Path>) -> Result<Self> {
        Self::from_bytes(std::fs::read(path)?)
    }

    /// Stretches the picture: `1.0` is its natural size, `0.5` half of it. The displayed size is never
    /// less than a pixel.
    pub fn scale(mut self, x: f64, y: f64) -> Self {
        self.scale_x = x;
        self.scale_y = y;
        self
    }

    /// Sets the displayed size in pixels (96 to the inch), whatever the picture's own size.
    pub fn size(mut self, width: u32, height: u32) -> Self {
        let (w, h) = self.natural_size();
        self.scale_x = width as f64 / w;
        self.scale_y = height as f64 / h;
        self
    }

    /// Moves the picture right and down from the top left corner of its cell, in pixels.
    pub fn offset(mut self, x: u32, y: u32) -> Self {
        self.x_offset = x;
        self.y_offset = y;
        self
    }

    /// Alternative text for screen readers (Excel's "Alt Text" box).
    pub fn alt_text(mut self, text: &str) -> Self {
        self.alt_text = Some(text.to_string());
        self
    }

    /// The picture's width in pixels, as stored in the file.
    pub fn pixel_width(&self) -> u32 {
        self.width
    }

    /// The picture's height in pixels, as stored in the file.
    pub fn pixel_height(&self) -> u32 {
        self.height
    }

    /// The size in 96-dpi pixels before scaling: a 144-dpi picture of 200 pixels is 100 wide.
    fn natural_size(&self) -> (f64, f64) {
        (self.width as f64 * 96.0 / self.dpi_x, self.height as f64 * 96.0 / self.dpi_y)
    }

    /// The displayed size in 96-dpi pixels, after scaling.
    pub(crate) fn display_size(&self) -> (f64, f64) {
        let (w, h) = self.natural_size();
        ((w * self.scale_x).max(1.0), (h * self.scale_y).max(1.0))
    }
}

/// A resolution a file might claim is zero or absurd; Excel's own default is 96.
fn sane_dpi(dpi: f64) -> f64 {
    if dpi.is_finite() && (1.0..=10_000.0).contains(&dpi) { dpi } else { 96.0 }
}

fn be16(b: &[u8], at: usize) -> Option<u32> {
    Some(u16::from_be_bytes([*b.get(at)?, *b.get(at + 1)?]) as u32)
}

fn be32(b: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_be_bytes([*b.get(at)?, *b.get(at + 1)?, *b.get(at + 2)?, *b.get(at + 3)?]))
}

fn bad(what: &str) -> Error {
    Error::Invalid(format!("not a readable picture: {what}"))
}

/// Format, width, height and resolution (dots per inch, 0 when the file does not say).
fn read_header(b: &[u8]) -> Result<(ImageFormat, u32, u32, f64, f64)> {
    if b.starts_with(b"\x89PNG\r\n\x1a\n") {
        let (w, h) = (be32(b, 16).ok_or_else(|| bad("PNG header cut short"))?, be32(b, 20).ok_or_else(|| bad("PNG header cut short"))?);
        // Chunks: length, type, data, crc. pHYs comes before the pixels.
        let (mut dx, mut dy) = (0.0, 0.0);
        let mut at = 8;
        while let (Some(len), Some(kind)) = (be32(b, at), b.get(at + 4..at + 8)) {
            if kind == b"pHYs" {
                if let (Some(x), Some(y), Some(1)) = (be32(b, at + 8), be32(b, at + 12), b.get(at + 16).map(|&u| u as u32)) {
                    dx = x as f64 * 0.0254;
                    dy = y as f64 * 0.0254;
                }
                break;
            }
            if kind == b"IDAT" || kind == b"IEND" {
                break;
            }
            at += 12 + len as usize;
        }
        return Ok((ImageFormat::Png, w, h, dx, dy));
    }
    if b.starts_with(b"GIF87a") || b.starts_with(b"GIF89a") {
        let w = u16::from_le_bytes([
            *b.get(6).ok_or_else(|| bad("GIF header cut short"))?,
            *b.get(7).ok_or_else(|| bad("GIF header cut short"))?,
        ]);
        let h = u16::from_le_bytes([
            *b.get(8).ok_or_else(|| bad("GIF header cut short"))?,
            *b.get(9).ok_or_else(|| bad("GIF header cut short"))?,
        ]);
        return Ok((ImageFormat::Gif, w as u32, h as u32, 0.0, 0.0));
    }
    if b.starts_with(&[0xFF, 0xD8]) {
        let (mut dx, mut dy) = (0.0, 0.0);
        let mut at = 2;
        loop {
            // Skip to the next marker; 0xFF bytes may repeat as padding.
            while b.get(at) == Some(&0xFF) && b.get(at + 1) == Some(&0xFF) {
                at += 1;
            }
            if b.get(at) != Some(&0xFF) {
                return Err(bad("JPEG markers out of step"));
            }
            let marker = *b.get(at + 1).ok_or_else(|| bad("JPEG cut short"))?;
            at += 2;
            // Markers with no length.
            if marker == 0x01 || (0xD0..=0xD8).contains(&marker) {
                continue;
            }
            let len = be16(b, at).ok_or_else(|| bad("JPEG cut short"))? as usize;
            match marker {
                0xE0 if b.get(at + 2..at + 7) == Some(b"JFIF\0") => {
                    let units = b.get(at + 9).copied().unwrap_or(0);
                    let (x, y) = (be16(b, at + 10).unwrap_or(0) as f64, be16(b, at + 12).unwrap_or(0) as f64);
                    match units {
                        1 => (dx, dy) = (x, y),
                        2 => (dx, dy) = (x * 2.54, y * 2.54),
                        _ => {}
                    }
                }
                0xC0..=0xC3 | 0xC5..=0xC7 | 0xC9..=0xCB | 0xCD..=0xCF => {
                    let h = be16(b, at + 3).ok_or_else(|| bad("JPEG cut short"))?;
                    let w = be16(b, at + 5).ok_or_else(|| bad("JPEG cut short"))?;
                    return Ok((ImageFormat::Jpeg, w, h, dx, dy));
                }
                0xDA => return Err(bad("JPEG has no size before its pixels")),
                _ => {}
            }
            at += len;
        }
    }
    Err(Error::Invalid("pictures must be PNG, JPEG or GIF".into()))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn png(w: u32, h: u32, phys: Option<u32>) -> Vec<u8> {
        let mut b = b"\x89PNG\r\n\x1a\n".to_vec();
        b.extend_from_slice(&13u32.to_be_bytes());
        b.extend_from_slice(b"IHDR");
        b.extend_from_slice(&w.to_be_bytes());
        b.extend_from_slice(&h.to_be_bytes());
        b.extend_from_slice(&[8, 2, 0, 0, 0, 0, 0, 0, 0]);
        if let Some(ppm) = phys {
            b.extend_from_slice(&9u32.to_be_bytes());
            b.extend_from_slice(b"pHYs");
            b.extend_from_slice(&ppm.to_be_bytes());
            b.extend_from_slice(&ppm.to_be_bytes());
            b.push(1);
            b.extend_from_slice(&[0; 4]);
        }
        b.extend_from_slice(&0u32.to_be_bytes());
        b.extend_from_slice(b"IDAT");
        b
    }

    #[test]
    fn png_size_and_dpi() {
        let img = Image::from_bytes(png(200, 100, None)).unwrap();
        assert_eq!((img.pixel_width(), img.pixel_height()), (200, 100));
        assert_eq!(img.display_size(), (200.0, 100.0));
        // 5669 pixels a metre is 144 dpi.
        let img = Image::from_bytes(png(200, 100, Some(5669))).unwrap();
        let (w, _) = img.display_size();
        assert!((w - 133.4).abs() < 0.5, "{w}");
    }

    #[test]
    fn scale_and_size() {
        let img = Image::from_bytes(png(200, 100, None)).unwrap().scale(0.5, 2.0);
        assert_eq!(img.display_size(), (100.0, 200.0));
        let img = Image::from_bytes(png(200, 100, None)).unwrap().size(50, 50);
        assert_eq!(img.display_size(), (50.0, 50.0));
    }

    #[test]
    fn gif_and_jpeg() {
        let mut gif = b"GIF89a".to_vec();
        gif.extend_from_slice(&[10, 0, 20, 0]);
        let img = Image::from_bytes(gif).unwrap();
        assert_eq!((img.format, img.pixel_width(), img.pixel_height()), (ImageFormat::Gif, 10, 20));
        // SOI, JFIF at 72 dpi, SOF0 of 30 wide by 40 high.
        let mut jpg = vec![0xFF, 0xD8, 0xFF, 0xE0, 0, 16];
        jpg.extend_from_slice(b"JFIF\0");
        jpg.extend_from_slice(&[1, 1, 1, 0, 72, 0, 72, 0, 0]);
        jpg.extend_from_slice(&[0xFF, 0xC0, 0, 11, 8, 0, 40, 0, 30, 1, 1, 0x11, 0]);
        let img = Image::from_bytes(jpg).unwrap();
        assert_eq!((img.format, img.pixel_width(), img.pixel_height()), (ImageFormat::Jpeg, 30, 40));
        let (w, h) = img.display_size();
        assert!((w - 40.0).abs() < 1e-9 && (h - 160.0 / 3.0).abs() < 1e-9);
    }

    #[test]
    fn rejects_other_files() {
        assert!(Image::from_bytes(b"BM not supported".to_vec()).is_err());
        assert!(Image::from_bytes(vec![0xFF, 0xD8, 0xFF]).is_err());
    }
}
