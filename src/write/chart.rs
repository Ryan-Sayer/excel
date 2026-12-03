//! Charts on a worksheet: build a [`Chart`] of a [`ChartKind`] from one or more [`Series`] and put it
//! on a sheet with [`Worksheet::insert_chart`](super::Worksheet::insert_chart).

use super::format::Color;
use crate::cell::parse_cell_bytes;
use crate::error::{Error, Result};
use crate::escape::escape;

/// The kind of chart, for [`Chart::new`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ChartKind {
    /// Vertical bars.
    Column,
    /// Horizontal bars.
    Bar,
    /// Lines with markers.
    Line,
    /// A pie (only the first series is drawn).
    Pie,
    /// A doughnut: a pie with a hole, one ring a series.
    Doughnut,
    /// Points on an x and y axis. A series' categories are its x values.
    Scatter,
    /// Filled areas under lines.
    Area,
}

/// How the series of a column, bar, line or area chart sit together. Pie, doughnut and scatter
/// charts ignore it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum Grouping {
    /// Side by side (column and bar) or each on its own (line and area).
    #[default]
    Clustered,
    /// Piled on top of each other.
    Stacked,
    /// Piled up and scaled so each category adds to 100%.
    PercentStacked,
}

/// Where the legend goes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum Legend {
    /// To the right of the plot.
    #[default]
    Right,
    /// To the left.
    Left,
    /// Above.
    Top,
    /// Below.
    Bottom,
    /// No legend.
    None,
}

#[derive(Debug, Clone)]
enum SeriesName {
    Text(String),
    Range(String),
}

/// One series of a chart: a run of values, with optional name, categories and colour.
///
/// Ranges are written `Sheet1!$A$2:$A$10`, `'My Data'!A2:A10` or just `A2:A10` (the sheet the chart
/// sits on). Sheet names are quoted for you where Excel needs it.
#[derive(Debug, Clone)]
pub struct Series {
    values: String,
    name: Option<SeriesName>,
    categories: Option<String>,
    colour: Option<Color>,
}

impl Series {
    /// A series from a range of values.
    pub fn new(values: &str) -> Self {
        Series { values: values.to_string(), name: None, categories: None, colour: None }
    }

    /// The series' name, as the text shown in the legend.
    pub fn name(mut self, name: &str) -> Self {
        self.name = Some(SeriesName::Text(name.to_string()));
        self
    }

    /// The series' name, read from a cell such as `Data!$B$1`.
    pub fn name_from(mut self, cell: &str) -> Self {
        self.name = Some(SeriesName::Range(cell.to_string()));
        self
    }

    /// The labels along the category axis (the x values of a scatter chart).
    pub fn categories(mut self, range: &str) -> Self {
        self.categories = Some(range.to_string());
        self
    }

    /// The colour of the series' bars, line or area. Pie and doughnut charts keep Excel's own colours.
    pub fn colour(mut self, colour: Color) -> Self {
        self.colour = Some(colour);
        self
    }
}

/// A chart to put on a sheet with [`super::Worksheet::insert_chart`]. Excel reads the series
/// ranges itself, so the chart follows the cells.
///
/// Make one with [`Chart::new`], then chain the methods. It is 480 by 288 pixels with the legend on the
/// right unless you say otherwise.
///
/// ```
/// use excel::write::{Chart, ChartKind, Grouping, Legend, Series, Workbook};
///
/// let mut book = Workbook::new();
/// let id = book.add_sheet("Data")?;
/// let sheet = book.sheet(id);
/// sheet.write(0, 1, "Widgets", None)?.write(0, 2, "Gadgets", None)?;
/// for (i, m) in ["Jan", "Feb", "Mar"].iter().enumerate() {
///     let r = i as u32 + 1;
///     sheet.write(r, 0, *m, None)?.write(r, 1, f64::from(r) * 3.0, None)?.write(r, 2, f64::from(r) * 2.0, None)?;
/// }
/// let chart = Chart::new(ChartKind::Column)
///     .title("Sales by month")
///     .series(Series::new("B2:B4").name_from("B1").categories("A2:A4"))
///     .series(Series::new("C2:C4").name_from("C1").categories("A2:A4"))
///     .grouping(Grouping::Stacked)
///     .legend(Legend::Bottom)
///     .x_axis_title("Month")
///     .y_axis_title("Units")
///     .size(600, 340);
/// sheet.insert_chart(1, 4, chart)?;
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone)]
pub struct Chart {
    pub(crate) kind: ChartKind,
    title: Option<String>,
    series: Vec<Series>,
    x_title: Option<String>,
    y_title: Option<String>,
    legend: Legend,
    grouping: Grouping,
    pub(crate) width: u32,
    pub(crate) height: u32,
    pub(crate) x_offset: u32,
    pub(crate) y_offset: u32,
    pub(crate) alt_text: Option<String>,
}

impl Chart {
    /// An empty chart of one kind, 480 by 288 pixels. Add at least one [`series`](Chart::series), or
    /// [`Worksheet::insert_chart`](super::Worksheet::insert_chart) refuses it.
    pub fn new(kind: ChartKind) -> Self {
        Chart {
            kind,
            title: None,
            series: Vec::new(),
            x_title: None,
            y_title: None,
            legend: Legend::Right,
            grouping: Grouping::Clustered,
            width: 480,
            height: 288,
            x_offset: 0,
            y_offset: 0,
            alt_text: None,
        }
    }

    /// The title above the chart.
    pub fn title(mut self, title: &str) -> Self {
        self.title = Some(title.to_string());
        self
    }

    /// Adds a series. A pie draws only the first; a doughnut draws one ring for each.
    pub fn series(mut self, series: Series) -> Self {
        self.series.push(series);
        self
    }

    /// The title of the category axis (the horizontal one, except in a bar chart).
    pub fn x_axis_title(mut self, title: &str) -> Self {
        self.x_title = Some(title.to_string());
        self
    }

    /// The title of the value axis (the vertical one, except in a bar chart).
    pub fn y_axis_title(mut self, title: &str) -> Self {
        self.y_title = Some(title.to_string());
        self
    }

    /// Where the legend goes, or [`Legend::None`].
    pub fn legend(mut self, legend: Legend) -> Self {
        self.legend = legend;
        self
    }

    /// Clustered, stacked or percent-stacked series.
    pub fn grouping(mut self, grouping: Grouping) -> Self {
        self.grouping = grouping;
        self
    }

    /// The size in pixels (at least 1 each way). The default is 480 by 288.
    pub fn size(mut self, width: u32, height: u32) -> Self {
        self.width = width.max(1);
        self.height = height.max(1);
        self
    }

    /// Moves the chart right and down from the top left of its cell, in pixels.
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

    /// Checks the series and spells every range the way Excel wants. `sheet` is where plain
    /// `A2:A10` ranges point.
    pub(crate) fn resolve(&mut self, sheet: &str) -> Result<()> {
        if self.series.is_empty() {
            return Err(Error::Invalid("a chart needs at least one series".into()));
        }
        for s in &mut self.series {
            s.values = range_ref(&s.values, sheet)?;
            if let Some(c) = &s.categories {
                s.categories = Some(range_ref(c, sheet)?);
            }
            if let Some(SeriesName::Range(r)) = &s.name {
                s.name = Some(SeriesName::Range(range_ref(r, sheet)?));
            }
        }
        Ok(())
    }

    /// The chart part (`xl/charts/chartN.xml`). Ranges must already be resolved.
    pub(crate) fn xml(&self) -> Vec<u8> {
        let mut x = String::with_capacity(2048);
        x.push_str("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><c:roundedCorners val=\"0\"/><c:chart>");
        if let Some(t) = &self.title {
            title_xml(&mut x, t, false, false);
        }
        x.push_str(&format!("<c:autoTitleDeleted val=\"{}\"/><c:plotArea><c:layout/>", u8::from(self.title.is_none())));
        let (cat_id, val_id) = ("500000001", "500000002");
        let ax = format!("<c:axId val=\"{cat_id}\"/><c:axId val=\"{val_id}\"/>");
        let grouping = |standard: &'static str| match self.grouping {
            Grouping::Clustered => standard,
            Grouping::Stacked => "stacked",
            Grouping::PercentStacked => "percentStacked",
        };
        match self.kind {
            ChartKind::Column | ChartKind::Bar => {
                let dir = if self.kind == ChartKind::Column { "col" } else { "bar" };
                x.push_str(&format!(
                    "<c:barChart><c:barDir val=\"{dir}\"/><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>",
                    grouping("clustered")
                ));
                self.series_xml(&mut x);
                x.push_str("<c:gapWidth val=\"150\"/>");
                if self.grouping != Grouping::Clustered {
                    x.push_str("<c:overlap val=\"100\"/>");
                }
                x.push_str(&ax);
                x.push_str("</c:barChart>");
            }
            ChartKind::Line => {
                x.push_str(&format!("<c:lineChart><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>", grouping("standard")));
                self.series_xml(&mut x);
                x.push_str("<c:marker val=\"1\"/>");
                x.push_str(&ax);
                x.push_str("</c:lineChart>");
            }
            ChartKind::Area => {
                x.push_str(&format!("<c:areaChart><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>", grouping("standard")));
                self.series_xml(&mut x);
                x.push_str(&ax);
                x.push_str("</c:areaChart>");
            }
            ChartKind::Pie => {
                x.push_str("<c:pieChart><c:varyColors val=\"1\"/>");
                self.series_xml(&mut x);
                x.push_str("<c:firstSliceAng val=\"0\"/></c:pieChart>");
            }
            ChartKind::Doughnut => {
                x.push_str("<c:doughnutChart><c:varyColors val=\"1\"/>");
                self.series_xml(&mut x);
                x.push_str("<c:firstSliceAng val=\"0\"/><c:holeSize val=\"50\"/></c:doughnutChart>");
            }
            ChartKind::Scatter => {
                x.push_str("<c:scatterChart><c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/>");
                self.series_xml(&mut x);
                x.push_str(&ax);
                x.push_str("</c:scatterChart>");
            }
        }
        let percent = self.grouping == Grouping::PercentStacked
            && matches!(self.kind, ChartKind::Column | ChartKind::Bar | ChartKind::Line | ChartKind::Area);
        match self.kind {
            ChartKind::Pie | ChartKind::Doughnut => {}
            ChartKind::Scatter => {
                axis_xml(&mut x, "valAx", cat_id, val_id, "b", self.x_title.as_deref(), false, "midCat", false);
                axis_xml(&mut x, "valAx", val_id, cat_id, "l", self.y_title.as_deref(), true, "midCat", false);
            }
            _ => {
                let horizontal = self.kind == ChartKind::Bar;
                let (cat_pos, val_pos) = if horizontal { ("l", "b") } else { ("b", "l") };
                let between = if self.kind == ChartKind::Area { "midCat" } else { "between" };
                axis_xml(&mut x, "catAx", cat_id, val_id, cat_pos, self.x_title.as_deref(), horizontal, "", false);
                axis_xml(&mut x, "valAx", val_id, cat_id, val_pos, self.y_title.as_deref(), !horizontal, between, percent);
            }
        }
        x.push_str("</c:plotArea>");
        let pos = match self.legend {
            Legend::Right => Some("r"),
            Legend::Left => Some("l"),
            Legend::Top => Some("t"),
            Legend::Bottom => Some("b"),
            Legend::None => None,
        };
        if let Some(p) = pos {
            x.push_str(&format!("<c:legend><c:legendPos val=\"{p}\"/><c:overlay val=\"0\"/></c:legend>"));
        }
        x.push_str("<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart></c:chartSpace>");
        x.into_bytes()
    }

    fn series_xml(&self, x: &mut String) {
        let pie = matches!(self.kind, ChartKind::Pie | ChartKind::Doughnut);
        for (i, s) in self.series.iter().enumerate() {
            x.push_str(&format!("<c:ser><c:idx val=\"{i}\"/><c:order val=\"{i}\"/>"));
            match &s.name {
                Some(SeriesName::Text(t)) => x.push_str(&format!("<c:tx><c:v>{}</c:v></c:tx>", escape(t))),
                Some(SeriesName::Range(r)) => x.push_str(&format!("<c:tx><c:strRef><c:f>{}</c:f></c:strRef></c:tx>", escape(r))),
                None => {}
            }
            let fill = s.colour.filter(|_| !pie).map(|c| format!("<a:solidFill><a:srgbClr val=\"{:06X}\"/></a:solidFill>", c.0));
            match self.kind {
                ChartKind::Column | ChartKind::Bar | ChartKind::Area => {
                    if let Some(f) = &fill {
                        x.push_str(&format!("<c:spPr>{f}</c:spPr>"));
                    }
                    if self.kind != ChartKind::Area {
                        x.push_str("<c:invertIfNegative val=\"0\"/>");
                    }
                }
                ChartKind::Line => {
                    if let Some(f) = &fill {
                        x.push_str(&format!("<c:spPr><a:ln w=\"28575\" cap=\"rnd\">{f}<a:round/></a:ln></c:spPr>"));
                        x.push_str(&format!("<c:marker><c:symbol val=\"circle\"/><c:size val=\"5\"/><c:spPr>{f}</c:spPr></c:marker>"));
                    }
                }
                ChartKind::Scatter => {
                    // Points only: hide the joining line.
                    x.push_str("<c:spPr><a:ln w=\"19050\"><a:noFill/></a:ln></c:spPr>");
                    let f = fill.as_deref().unwrap_or("");
                    let sp = if f.is_empty() { String::new() } else { format!("<c:spPr>{f}</c:spPr>") };
                    x.push_str(&format!("<c:marker><c:symbol val=\"circle\"/><c:size val=\"7\"/>{sp}</c:marker>"));
                }
                ChartKind::Pie | ChartKind::Doughnut => {}
            }
            if let Some(c) = &s.categories {
                if self.kind == ChartKind::Scatter {
                    x.push_str(&format!(
                        "<c:xVal><c:numRef><c:f>{}</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>{}</c:f></c:numRef></c:yVal>",
                        escape(c),
                        escape(&s.values)
                    ));
                } else {
                    x.push_str(&format!(
                        "<c:cat><c:strRef><c:f>{}</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>{}</c:f></c:numRef></c:val>",
                        escape(c),
                        escape(&s.values)
                    ));
                }
            } else if self.kind == ChartKind::Scatter {
                x.push_str(&format!("<c:yVal><c:numRef><c:f>{}</c:f></c:numRef></c:yVal>", escape(&s.values)));
            } else {
                x.push_str(&format!("<c:val><c:numRef><c:f>{}</c:f></c:numRef></c:val>", escape(&s.values)));
            }
            if matches!(self.kind, ChartKind::Line | ChartKind::Scatter) {
                x.push_str("<c:smooth val=\"0\"/>");
            }
            x.push_str("</c:ser>");
        }
    }
}

fn title_xml(x: &mut String, text: &str, vertical: bool, axis: bool) {
    let body = if vertical { "<a:bodyPr rot=\"-5400000\" vert=\"horz\"/>" } else { "<a:bodyPr/>" };
    // Excel's own sizes: 14 point for the chart title, 10 point for an axis title.
    let (size, bold) = if axis { (1000, 1) } else { (1400, 0) };
    x.push_str(&format!(
        "<c:title><c:tx><c:rich>{body}<a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"{size}\" b=\"{bold}\"/></a:pPr><a:r><a:rPr lang=\"en-ZA\" sz=\"{size}\" b=\"{bold}\"/><a:t>{}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>",
        escape(text)
    ));
}

#[allow(clippy::too_many_arguments)]
fn axis_xml(
    x: &mut String,
    tag: &str,
    id: &str,
    cross: &str,
    pos: &str,
    title: Option<&str>,
    vertical: bool,
    between: &str,
    percent: bool,
) {
    x.push_str(&format!(
        "<c:{tag}><c:axId val=\"{id}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"{pos}\"/>"
    ));
    if tag == "valAx" {
        x.push_str("<c:majorGridlines><c:spPr><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"D9D9D9\"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>");
    }
    if let Some(t) = title {
        title_xml(x, t, vertical, true);
    }
    if percent {
        x.push_str("<c:numFmt formatCode=\"0%\" sourceLinked=\"0\"/>");
    } else {
        x.push_str("<c:numFmt formatCode=\"General\" sourceLinked=\"1\"/>");
    }
    x.push_str(&format!("<c:majorTickMark val=\"out\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{cross}\"/><c:crosses val=\"autoZero\"/>"));
    if tag == "catAx" {
        x.push_str("<c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/>");
    } else {
        x.push_str(&format!("<c:crossBetween val=\"{between}\"/>"));
    }
    x.push_str(&format!("</c:{tag}>"));
}

/// Whether a sheet name has to be quoted inside a reference.
fn needs_quotes(sheet: &str) -> bool {
    let mut chars = sheet.chars();
    let plain_start = chars.next().is_some_and(|c| c.is_alphabetic() || c == '_');
    let plain = plain_start && sheet.chars().all(|c| c.is_alphanumeric() || c == '_' || c == '.');
    // Names that read as a cell (A1) or as R1C1 need quotes too.
    !plain || parse_cell_bytes(sheet.as_bytes()).is_some() || matches!(sheet.to_ascii_uppercase().as_str(), "R" | "C")
}

/// Spells a range the way Excel stores it in a chart: `Sheet1!$A$2:$A$10`, `'My Data'!$B$1`.
pub(crate) fn range_ref(text: &str, default_sheet: &str) -> Result<String> {
    let bad = || Error::Invalid(format!("{text:?} is not a range such as Sheet1!$A$2:$A$10 or A2:A10"));
    let t = text.trim().trim_start_matches('=');
    let (sheet, range) = match t.rfind('!') {
        Some(at) => {
            let s = &t[..at];
            let s = match s.strip_prefix('\'') {
                Some(inner) => inner.strip_suffix('\'').ok_or_else(bad)?.replace("''", "'"),
                None => s.to_string(),
            };
            if s.is_empty() {
                return Err(bad());
            }
            (s, &t[at + 1..])
        }
        None => (default_sheet.to_string(), t),
    };
    let (a, b) = range.split_once(':').unwrap_or((range, range));
    let (r0, c0) = parse_cell_bytes(a.as_bytes()).ok_or_else(bad)?;
    let (r1, c1) = parse_cell_bytes(b.as_bytes()).ok_or_else(bad)?;
    let first = crate::cell::cell_name(r0.min(r1), c0.min(c1));
    let last = crate::cell::cell_name(r0.max(r1), c0.max(c1));
    let absolute = |name: &str| {
        let split = name.find(|c: char| c.is_ascii_digit()).unwrap_or(name.len());
        format!("${}${}", &name[..split], &name[split..])
    };
    let name = if sheet.contains('\'') || needs_quotes(&sheet) { format!("'{}'", sheet.replace('\'', "''")) } else { sheet };
    Ok(if first == last { format!("{name}!{}", absolute(&first)) } else { format!("{name}!{}:{}", absolute(&first), absolute(&last)) })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn ranges_are_spelled_for_excel() {
        assert_eq!(range_ref("A2:A10", "Data").unwrap(), "Data!$A$2:$A$10");
        assert_eq!(range_ref("Data!$B$2:$B$13", "X").unwrap(), "Data!$B$2:$B$13");
        assert_eq!(range_ref("=my data!b1", "X").unwrap(), "'my data'!$B$1");
        assert_eq!(range_ref("'It''s'!A1:B2", "X").unwrap(), "'It''s'!$A$1:$B$2");
        assert_eq!(range_ref("A1", "Q1 2026").unwrap(), "'Q1 2026'!$A$1");
        assert_eq!(range_ref("A1", "A1").unwrap(), "'A1'!$A$1");
        assert_eq!(range_ref("A10:A2", "S").unwrap(), "S!$A$2:$A$10");
        assert!(range_ref("A:A", "S").is_err());
        assert!(range_ref("nonsense", "S").is_err());
        assert!(range_ref("!A1", "S").is_err());
    }

    fn xml(mut chart: Chart) -> String {
        chart.resolve("Data").unwrap();
        String::from_utf8(chart.xml()).unwrap()
    }

    #[test]
    fn chart_xml_matches_the_kind() {
        let s = || Series::new("B2:B5").name("Rand").categories("A2:A5");
        let col = xml(Chart::new(ChartKind::Column).title("T & U").series(s()));
        assert!(col.contains("<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>"));
        assert!(col.contains("<c:f>Data!$B$2:$B$5</c:f>") && col.contains("<c:v>Rand</c:v>"));
        assert!(col.contains("T &amp; U") && col.contains("<c:legendPos val=\"r\"/>"));
        assert!(!col.contains("overlap"));
        let pct = xml(Chart::new(ChartKind::Bar).grouping(Grouping::PercentStacked).legend(Legend::None).series(s()));
        assert!(pct.contains("percentStacked") && pct.contains("<c:overlap val=\"100\"/>") && pct.contains("0%"));
        assert!(!pct.contains("<c:legend>") && pct.contains("<c:autoTitleDeleted val=\"1\"/>"));
        let sc = xml(Chart::new(ChartKind::Scatter).series(s()));
        assert!(sc.contains("<c:xVal>") && sc.contains("<c:yVal>") && !sc.contains("<c:catAx>"));
        let pie = xml(Chart::new(ChartKind::Pie).series(s()));
        assert!(pie.contains("<c:pieChart>") && !pie.contains("<c:valAx>"));
        assert!(xml(Chart::new(ChartKind::Doughnut).series(s())).contains("<c:holeSize"));
    }
}
