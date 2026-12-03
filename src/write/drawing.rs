//! The drawing part of a sheet: its pictures and charts, anchored to cells.

use std::collections::{BTreeSet, HashMap};

use super::chart::Chart;
use super::image::Image;
use crate::escape::escape;
use crate::zip::NewPart;

/// Pixels to English Metric Units (96 to the inch).
const EMU_PER_PIXEL: u64 = 9525;

/// A picture or chart on a sheet and the cell it hangs from.
#[derive(Debug, Clone)]
pub(crate) enum Placed {
    Image { row: u32, col: u16, image: Image },
    Chart { row: u32, col: u16, chart: Chart },
}

/// Picture files for the whole workbook: the same bytes twice are stored once.
#[derive(Default)]
pub(crate) struct Media<'a> {
    files: Vec<(&'a [u8], &'static str)>,
    index: HashMap<&'a [u8], usize>,
    pub extensions: BTreeSet<(&'static str, &'static str)>,
}

impl<'a> Media<'a> {
    /// The 1-based number of the picture's file, adding it if it is new.
    fn add(&mut self, image: &'a Image) -> usize {
        if let Some(&n) = self.index.get(image.data.as_slice()) {
            return n;
        }
        self.files.push((&image.data, image.format.extension()));
        self.index.insert(&image.data, self.files.len());
        self.extensions.insert((image.format.extension(), image.format.content_type()));
        self.files.len()
    }

    /// The `xl/media/imageN.ext` parts.
    pub fn parts(&self) -> impl Iterator<Item = NewPart> + '_ {
        self.files.iter().enumerate().map(|(i, (data, ext))| NewPart::whole(format!("xl/media/image{}.{ext}", i + 1), data.to_vec()))
    }
}

/// What one sheet's drawing adds to the package.
pub(crate) struct Built {
    pub drawing: Vec<u8>,
    pub rels: Vec<u8>,
    pub charts: Vec<NewPart>,
}

fn anchor(x: &mut String, row: u32, col: u16, x_offset: u32, y_offset: u32, width_px: f64, height_px: f64) {
    x.push_str(&format!(
        "<xdr:oneCellAnchor><xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>{}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:from><xdr:ext cx=\"{}\" cy=\"{}\"/>",
        u64::from(x_offset) * EMU_PER_PIXEL,
        u64::from(y_offset) * EMU_PER_PIXEL,
        (width_px * EMU_PER_PIXEL as f64).round() as u64,
        (height_px * EMU_PER_PIXEL as f64).round() as u64,
    ));
}

fn alt(text: &Option<String>) -> String {
    text.as_ref().map(|t| format!(" descr=\"{}\"", escape(t))).unwrap_or_default()
}

/// Builds `xl/drawings/drawingN.xml` for a sheet, its relationships and its chart parts. Charts
/// are numbered from `*chart_no`, which moves on.
pub(crate) fn build<'a>(items: &'a [Placed], media: &mut Media<'a>, chart_no: &mut usize) -> Built {
    let mut x = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">",
    );
    let mut rels = String::new();
    let mut charts = Vec::new();
    for (i, item) in items.iter().enumerate() {
        let rid = format!("rId{}", i + 1);
        let shape_id = i + 2;
        match item {
            Placed::Image { row, col, image } => {
                let n = media.add(image);
                let ext = image.format.extension();
                rels.push_str(&format!("<Relationship Id=\"{rid}\" Type=\"{}/image\" Target=\"../media/image{n}.{ext}\"/>", super::REL));
                let (w, h) = image.display_size();
                anchor(&mut x, *row, *col, image.x_offset, image.y_offset, w, h);
                let (cx, cy) = ((w * EMU_PER_PIXEL as f64).round() as u64, (h * EMU_PER_PIXEL as f64).round() as u64);
                x.push_str(&format!(
                    "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"{shape_id}\" name=\"Picture {}\"{}/><xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r=\"{}\" r:embed=\"{rid}\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>",
                    i + 1,
                    alt(&image.alt_text),
                    super::REL,
                ));
            }
            Placed::Chart { row, col, chart } => {
                *chart_no += 1;
                let n = *chart_no;
                rels.push_str(&format!("<Relationship Id=\"{rid}\" Type=\"{}/chart\" Target=\"../charts/chart{n}.xml\"/>", super::REL));
                charts.push(NewPart::whole(format!("xl/charts/chart{n}.xml"), chart.xml()));
                anchor(&mut x, *row, *col, chart.x_offset, chart.y_offset, chart.width as f64, chart.height as f64);
                x.push_str(&format!(
                    "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{shape_id}\" name=\"Chart {}\"{}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"{}\" r:id=\"{rid}\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>",
                    i + 1,
                    alt(&chart.alt_text),
                    super::REL,
                ));
            }
        }
    }
    x.push_str("</xdr:wsDr>");
    Built { drawing: x.into_bytes(), rels: super::rels_xml(&rels), charts }
}
