//! How a sheet prints: Excel's Page Layout tab (orientation, paper, scaling, margins, centring) and its
//! header and footer.

use super::sheet::Worksheet;
use crate::error::{Error, Result};
use crate::escape::escape_plain_into;

/// A paper size, for [`Worksheet::set_paper`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Paper {
    /// US Letter, 8.5 × 11 in (Excel's default in the US).
    Letter,
    /// US Legal, 8.5 × 14 in.
    Legal,
    /// A3, 297 × 420 mm.
    A3,
    /// A4, 210 × 297 mm.
    A4,
    /// A5, 148 × 210 mm.
    A5,
}

impl Paper {
    fn code(self) -> u8 {
        match self {
            Paper::Letter => 1,
            Paper::Legal => 5,
            Paper::A3 => 8,
            Paper::A4 => 9,
            Paper::A5 => 11,
        }
    }
}

/// Everything about printing a sheet that has been changed from Excel's defaults.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct PageSetup {
    landscape: bool,
    paper: Option<Paper>,
    /// Pages wide and tall to fit the sheet onto; 0 is as many as it takes.
    fit: Option<(u16, u16)>,
    /// Left, right, top, bottom, header and footer, in inches.
    margins: Option<[f64; 6]>,
    center_horizontally: bool,
    center_vertically: bool,
    header: Option<String>,
    footer: Option<String>,
}

const DEFAULT_MARGINS: [f64; 6] = [0.7, 0.7, 0.75, 0.75, 0.3, 0.3];

impl PageSetup {
    pub(crate) fn fits(&self) -> bool {
        self.fit.is_some()
    }

    /// `<printOptions>`, `<pageMargins>`, `<pageSetup>` and `<headerFooter>`, in that order, as the
    /// sheet XML wants them after the hyperlinks.
    pub(crate) fn render(&self, out: &mut Vec<u8>) {
        if self.center_horizontally || self.center_vertically {
            out.extend_from_slice(b"<printOptions");
            if self.center_horizontally {
                out.extend_from_slice(b" horizontalCentered=\"1\"");
            }
            if self.center_vertically {
                out.extend_from_slice(b" verticalCentered=\"1\"");
            }
            out.extend_from_slice(b"/>");
        }
        let [left, right, top, bottom, header, footer] = self.margins.unwrap_or(DEFAULT_MARGINS);
        out.extend_from_slice(
            format!(
                "<pageMargins left=\"{left}\" right=\"{right}\" top=\"{top}\" bottom=\"{bottom}\" header=\"{header}\" footer=\"{footer}\"/>"
            )
            .as_bytes(),
        );
        if self.landscape || self.paper.is_some() || self.fit.is_some() {
            out.extend_from_slice(b"<pageSetup");
            if let Some(paper) = self.paper {
                out.extend_from_slice(format!(" paperSize=\"{}\"", paper.code()).as_bytes());
            }
            if let Some((wide, tall)) = self.fit {
                out.extend_from_slice(format!(" fitToWidth=\"{wide}\" fitToHeight=\"{tall}\"").as_bytes());
            }
            if self.landscape {
                out.extend_from_slice(b" orientation=\"landscape\"");
            }
            out.extend_from_slice(b"/>");
        }
        if self.header.is_some() || self.footer.is_some() {
            out.extend_from_slice(b"<headerFooter>");
            for (tag, text) in [("oddHeader", &self.header), ("oddFooter", &self.footer)] {
                if let Some(text) = text {
                    out.extend_from_slice(format!("<{tag}>").as_bytes());
                    escape_plain_into(out, text);
                    out.extend_from_slice(format!("</{tag}>").as_bytes());
                }
            }
            out.extend_from_slice(b"</headerFooter>");
        }
    }
}

/// Excel keeps a header or footer to 255 characters, codes included.
fn check_header_footer(text: &str) -> Result<()> {
    if text.encode_utf16().count() > 255 {
        return Err(Error::Invalid("a header or footer is longer than Excel's 255 characters".into()));
    }
    Ok(())
}

impl Worksheet {
    /// Prints the sheet across the page (landscape) instead of down it.
    pub fn set_landscape(&mut self) -> &mut Self {
        self.page.landscape = true;
        self
    }

    /// Prints the sheet down the page (portrait), Excel's default.
    pub fn set_portrait(&mut self) -> &mut Self {
        self.page.landscape = false;
        self
    }

    /// The paper the sheet prints on. Without it, Excel uses the printer's default.
    pub fn set_paper(&mut self, paper: Paper) -> &mut Self {
        self.page.paper = Some(paper);
        self
    }

    /// Shrinks the printout to fit `wide` pages across and `tall` pages down (Page Layout › Fit To).
    /// A 0 is "as many as it takes": `fit_to_pages(1, 0)` keeps every column on the page and lets the
    /// rows run on.
    pub fn fit_to_pages(&mut self, wide: u16, tall: u16) -> &mut Self {
        self.page.fit = Some((wide, tall));
        self
    }

    /// The page margins in inches: left, right, top and bottom. The header and footer sit 0.3 inches
    /// from the edge. A margin that is not a number, or is negative, leaves the margins as they were.
    pub fn set_margins(&mut self, left: f64, right: f64, top: f64, bottom: f64) -> &mut Self {
        let given = [left, right, top, bottom];
        if given.iter().all(|m| m.is_finite() && *m >= 0.0) {
            self.page.margins = Some([left, right, top, bottom, DEFAULT_MARGINS[4], DEFAULT_MARGINS[5]]);
        }
        self
    }

    /// Centres the printout between the left and right margins.
    pub fn center_horizontally(&mut self) -> &mut Self {
        self.page.center_horizontally = true;
        self
    }

    /// Centres the printout between the top and bottom margins.
    pub fn center_vertically(&mut self) -> &mut Self {
        self.page.center_vertically = true;
        self
    }

    /// The header printed at the top of every page, in Excel's codes: `&L`, `&C` and `&R` start the
    /// left, centre and right parts, `&P` is the page number, `&N` the number of pages, `&A` the
    /// sheet's name and `&8` the font size in points. A literal `&` is written `&&`.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for text over Excel's 255 characters.
    ///
    /// ```
    /// # let mut book = excel::write::Workbook::new();
    /// # let id = book.add_sheet("S")?;
    /// book.sheet(id).set_header("&C&A")?.set_footer("&LA Firm: payroll&RPage &P of &N")?;
    /// # Ok::<(), excel::Error>(())
    /// ```
    pub fn set_header(&mut self, text: &str) -> Result<&mut Self> {
        check_header_footer(text)?;
        self.page.header = Some(text.to_string());
        Ok(self)
    }

    /// The footer printed at the bottom of every page, in the codes [`set_header`](Worksheet::set_header)
    /// takes.
    ///
    /// # Errors
    ///
    /// [`Error::Invalid`] for text over Excel's 255 characters.
    pub fn set_footer(&mut self, text: &str) -> Result<&mut Self> {
        check_header_footer(text)?;
        self.page.footer = Some(text.to_string());
        Ok(self)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn xml(page: &PageSetup) -> String {
        let mut out = Vec::new();
        page.render(&mut out);
        String::from_utf8(out).unwrap()
    }

    #[test]
    fn defaults_write_only_the_margins() {
        assert_eq!(
            xml(&PageSetup::default()),
            "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>"
        );
    }

    #[test]
    fn everything_in_the_order_excel_wants() {
        let page = PageSetup {
            landscape: true,
            paper: Some(Paper::A4),
            fit: Some((1, 0)),
            margins: Some([0.4, 0.4, 0.75, 0.75, 0.3, 0.3]),
            center_horizontally: true,
            center_vertically: false,
            header: None,
            footer: Some("&LA & B&RPage &P of &N".into()),
        };
        assert_eq!(
            xml(&page),
            "<printOptions horizontalCentered=\"1\"/>\
             <pageMargins left=\"0.4\" right=\"0.4\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>\
             <pageSetup paperSize=\"9\" fitToWidth=\"1\" fitToHeight=\"0\" orientation=\"landscape\"/>\
             <headerFooter><oddFooter>&amp;LA &amp; B&amp;RPage &amp;P of &amp;N</oddFooter></headerFooter>"
        );
    }
}
