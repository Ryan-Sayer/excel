//! Formats that show the size of a value rather than a yes or no: data bars and colour scales (both
//! conditional formats), and sparklines, the small charts that sit inside one cell.

use crate::Area;
use crate::escape::escape_plain_into;

use super::Color;

/// Bars or colours over a range, for [`Worksheet::data_bars`](super::Worksheet::data_bars) and
/// [`Worksheet::colour_scale`](super::Worksheet::colour_scale).
#[derive(Debug, Clone)]
pub(crate) struct ScaleFormat {
    pub areas: Vec<Area>,
    pub scale: Scale,
}

#[derive(Debug, Clone)]
pub(crate) enum Scale {
    /// A bar in each cell, as long as the value is against the range's smallest and largest.
    Bars(Color),
    /// The lowest value in the first colour, the highest in the last, and (with three) the middle
    /// one (the 50th percentile) in the second.
    Colours(Vec<Color>),
}

impl ScaleFormat {
    /// The `<conditionalFormatting>` element, at `priority`.
    pub(crate) fn render(&self, out: &mut Vec<u8>, priority: usize) {
        let sqref = self.areas.iter().map(Area::name).collect::<Vec<_>>().join(" ");
        out.extend_from_slice(format!("<conditionalFormatting sqref=\"{sqref}\">").as_bytes());
        match &self.scale {
            Scale::Bars(colour) => {
                out.extend_from_slice(
                    format!(
                        "<cfRule type=\"dataBar\" priority=\"{priority}\"><dataBar><cfvo type=\"min\"/><cfvo type=\"max\"/><color rgb=\"{}\"/></dataBar></cfRule>",
                        colour.argb()
                    )
                    .as_bytes(),
                );
            }
            Scale::Colours(colours) => {
                out.extend_from_slice(
                    format!("<cfRule type=\"colorScale\" priority=\"{priority}\"><colorScale><cfvo type=\"min\"/>").as_bytes(),
                );
                if colours.len() == 3 {
                    out.extend_from_slice(b"<cfvo type=\"percentile\" val=\"50\"/>");
                }
                out.extend_from_slice(b"<cfvo type=\"max\"/>");
                for colour in colours {
                    out.extend_from_slice(format!("<color rgb=\"{}\"/>", colour.argb()).as_bytes());
                }
                out.extend_from_slice(b"</colorScale></cfRule>");
            }
        }
        out.extend_from_slice(b"</conditionalFormatting>");
    }
}

/// What a sparkline draws.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum SparklineKind {
    /// A line through the values.
    #[default]
    Line,
    /// A small column for each value.
    Column,
    /// Each value as up (positive) or down (negative), all the same height.
    WinLoss,
}

/// A group of sparklines that look alike: small charts, one in each cell, each drawn from its own
/// range of values. Put them on a sheet with
/// [`Worksheet::add_sparklines`](super::Worksheet::add_sparklines).
///
/// ```
/// use excel::write::{Color, SparklineKind, Sparklines, Workbook};
///
/// let mut book = Workbook::new();
/// let id = book.add_sheet("Sales")?;
/// let sheet = book.sheet(id);
/// for (row, values) in [[3.0, 5.0, 4.0, 8.0], [6.0, 2.0, 7.0, 5.0]].iter().enumerate() {
///     for (col, value) in values.iter().enumerate() {
///         sheet.write(row as u32, col as u16, *value, None)?;
///     }
/// }
/// // In E1 and E2, each from the four values to its left.
/// sheet.add_sparklines(
///     Sparklines::new(SparklineKind::Column)
///         .at(0, 4, "Sales!A1:D1")
///         .at(1, 4, "Sales!A2:D2")
///         .colour(Color::hex("#7D1A22"))
///         .high(Color::hex("#1E5B2E")),
/// )?;
/// # Ok::<(), excel::Error>(())
/// ```
#[derive(Debug, Clone)]
pub struct Sparklines {
    pub(crate) kind: SparklineKind,
    /// (row, column, the range it is drawn from).
    pub(crate) cells: Vec<(u32, u16, String)>,
    colour: Color,
    negative: Option<Color>,
    markers: Option<Color>,
    high: Option<Color>,
    low: Option<Color>,
    first: Option<Color>,
    last: Option<Color>,
    axis: bool,
    from_zero: bool,
    weight: Option<f64>,
}

impl Sparklines {
    /// An empty group of the given kind, in Excel's default blue.
    pub fn new(kind: SparklineKind) -> Self {
        Sparklines {
            kind,
            cells: Vec::new(),
            colour: Color::rgb(0x376092),
            negative: None,
            markers: None,
            high: None,
            low: None,
            first: None,
            last: None,
            axis: false,
            from_zero: false,
            weight: None,
        }
    }

    /// A sparkline in the cell at `row`, `col` (zero-based), drawn from `values`: one row or one
    /// column of cells, with its sheet's name, such as `Sales!B2:M2` or `'Month by month'!C9:N9`.
    pub fn at(mut self, row: u32, col: u16, values: &str) -> Self {
        let values = values.trim().trim_start_matches('=').replace('$', "");
        self.cells.push((row, col, values));
        self
    }

    /// The colour of the line or columns.
    pub fn colour(mut self, colour: Color) -> Self {
        self.colour = colour;
        self
    }

    /// Negative values in their own colour (columns and win/loss).
    pub fn negative(mut self, colour: Color) -> Self {
        self.negative = Some(colour);
        self
    }

    /// A marker on every point of a line.
    pub fn markers(mut self, colour: Color) -> Self {
        self.markers = Some(colour);
        self
    }

    /// The highest point in its own colour.
    pub fn high(mut self, colour: Color) -> Self {
        self.high = Some(colour);
        self
    }

    /// The lowest point in its own colour.
    pub fn low(mut self, colour: Color) -> Self {
        self.low = Some(colour);
        self
    }

    /// The first point in its own colour.
    pub fn first(mut self, colour: Color) -> Self {
        self.first = Some(colour);
        self
    }

    /// The last point in its own colour.
    pub fn last(mut self, colour: Color) -> Self {
        self.last = Some(colour);
        self
    }

    /// A line across at zero, shown when the values go below it.
    pub fn axis(mut self) -> Self {
        self.axis = true;
        self
    }

    /// Start every sparkline's scale at zero, so a small month looks small. Without it each one runs
    /// from its own lowest value to its highest, and its lowest point sits on the floor.
    pub fn from_zero(mut self) -> Self {
        self.from_zero = true;
        self
    }

    /// How thick a line is, in points (Excel's default is 0.75).
    pub fn line_weight(mut self, points: f64) -> Self {
        self.weight = Some(points);
        self
    }

    /// One `<x14:sparklineGroup>`.
    fn render(&self, out: &mut Vec<u8>) {
        out.extend_from_slice(b"<x14:sparklineGroup");
        match self.kind {
            SparklineKind::Line => {}
            SparklineKind::Column => out.extend_from_slice(b" type=\"column\""),
            SparklineKind::WinLoss => out.extend_from_slice(b" type=\"stacked\""),
        }
        if let Some(weight) = self.weight {
            out.extend_from_slice(format!(" lineWeight=\"{weight}\"").as_bytes());
        }
        if self.from_zero {
            out.extend_from_slice(b" manualMin=\"0\"");
        }
        out.extend_from_slice(b" displayEmptyCellsAs=\"gap\"");
        for (on, name) in [
            (self.markers.is_some(), "markers"),
            (self.high.is_some(), "high"),
            (self.low.is_some(), "low"),
            (self.first.is_some(), "first"),
            (self.last.is_some(), "last"),
            (self.negative.is_some(), "negative"),
            (self.axis, "displayXAxis"),
        ] {
            if on {
                out.extend_from_slice(format!(" {name}=\"1\"").as_bytes());
            }
        }
        if self.from_zero {
            out.extend_from_slice(b" minAxisType=\"custom\"");
        }
        out.push(b'>');
        // Excel writes every colour, in this order, whether or not it is shown.
        let or = |c: Option<Color>, fallback: u32| c.unwrap_or(Color::rgb(fallback)).argb();
        for (name, rgb) in [
            ("colorSeries", self.colour.argb()),
            ("colorNegative", or(self.negative, 0xD00000)),
            ("colorAxis", Color::BLACK.argb()),
            ("colorMarkers", or(self.markers, 0xD00000)),
            ("colorFirst", or(self.first, 0xD00000)),
            ("colorLast", or(self.last, 0xD00000)),
            ("colorHigh", or(self.high, 0xD00000)),
            ("colorLow", or(self.low, 0xD00000)),
        ] {
            out.extend_from_slice(format!("<x14:{name} rgb=\"{rgb}\"/>").as_bytes());
        }
        out.extend_from_slice(b"<x14:sparklines>");
        for (row, col, values) in &self.cells {
            out.extend_from_slice(b"<x14:sparkline><xm:f>");
            escape_plain_into(out, values);
            out.extend_from_slice(b"</xm:f><xm:sqref>");
            out.extend_from_slice(Area::new(*row, *col, *row, *col).name().as_bytes());
            out.extend_from_slice(b"</xm:sqref></x14:sparkline>");
        }
        out.extend_from_slice(b"</x14:sparklines></x14:sparklineGroup>");
    }
}

/// The worksheet's `<extLst>` holding its sparklines, or nothing when it has none. It is the last
/// thing in a worksheet.
pub(crate) fn render_ext(out: &mut Vec<u8>, groups: &[Sparklines]) {
    if groups.iter().all(|g| g.cells.is_empty()) {
        return;
    }
    out.extend_from_slice(
        b"<extLst><ext xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" uri=\"{05C60535-1F16-4fd2-B633-F4F36F0B64E0}\"><x14:sparklineGroups xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">",
    );
    // Excel lists the groups last-added first.
    for group in groups.iter().rev().filter(|g| !g.cells.is_empty()) {
        group.render(out);
    }
    out.extend_from_slice(b"</x14:sparklineGroups></ext></extLst>");
}
