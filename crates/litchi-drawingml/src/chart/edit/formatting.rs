//! Chart formatting shared by chart authoring and edits of existing parts.

use crate::color::{Rgb, Scheme};
use crate::lexical::attribute;
use litchi_ooxml_common::xml::{is_drawingml_chart_name, is_drawingml_name};
use quick_xml::{
    events::{BytesStart, Event},
    reader::NsReader,
};

/// A chart color, either fixed or selected from the document theme.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Color {
    /// A fixed sRGB color.
    Rgb(Rgb),
    /// A DrawingML theme slot.
    Scheme(Scheme),
}

/// A fill for a chart, plot area or series.
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum Fill {
    /// Suppress the fill.
    None,
    /// One color.
    Solid(Color),
    /// Equally spaced colors and a clockwise angle in degrees.
    Linear(Vec<Color>, u16),
}

/// Character properties to change. Unspecified properties retain their values.
#[derive(Default, Clone, Debug, PartialEq, Eq)]
pub struct Font {
    /// Font size in hundredths of a point.
    pub size: Option<crate::text::TextSize>,
    /// Text color.
    pub color: Option<Color>,
    /// Whether the text is bold.
    pub bold: Option<bool>,
    /// Latin typeface.
    pub name: Option<String>,
}

/// A chart or plot area outline.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Border {
    /// Stroke color.
    pub color: Color,
    /// Width in English metric units.
    pub width: u32,
    /// Optional line pattern.
    pub dash: Option<crate::line::PresetDash>,
}

/// Optional chart and plot area formatting.
#[derive(Default, Clone, Debug, PartialEq, Eq)]
pub struct Area {
    /// Interior paint.
    pub fill: Option<Fill>,
    /// Outline, or `Some(None)` to remove it.
    pub border: Option<Option<Border>>,
}

/// A classic chart setting, applied to every compatible plot group.
/// For lines and bars, the outer option controls visibility and the
/// inner option supplies styling. Enabling preserves any existing style.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum PlotChange {
    /// How blank cells are plotted.
    Blanks(crate::chart::types::DisplayBlanks),
    /// Plot only visible cells.
    VisibleOnly(bool),
    /// Show a table beneath the plot.
    DataTable(bool),
    /// Drop lines from data points to the category axis.
    DropLines(Option<Option<Border>>),
    /// Lines joining the highest and lowest values.
    HighLowLines(Option<Option<Border>>),
    /// Up/down bars with optional gap percentage and up/down colors.
    UpDownBars(Option<Option<(u16, Rgb, Rgb)>>),
    /// Lines connecting corresponding bars or pie sections.
    SeriesLines(bool),
    /// Leader lines on pie and doughnut data labels.
    LeaderLines(bool),
    /// Depth gap in percent (0 to 500).
    GapDepth(u16),
    /// Shape of 3-D bars.
    Shape(crate::chart::BarShape),
    /// Bubble area or width scale in percent.
    BubbleScale(crate::chart::bubble::Scale),
    /// Include negative bubble values.
    ShowNegative(bool),
    /// Interpret values as bubble areas or widths.
    Size(crate::chart::bubble::Size),
}

/// Formatting changes to a classic chart. Omitted values stay unchanged.
#[derive(Default, Clone, Debug, PartialEq, Eq)]
pub struct Formatting {
    /// Chart title text.
    pub title: Font,
    /// Whether the title overlaps the plot.
    pub overlay: Option<bool>,
    /// Legend text.
    pub legend: Font,
    /// Data labels.
    pub labels: Font,
    /// Chart background and outline.
    pub chart: Area,
    /// Plot background and outline.
    pub plot: Area,
    /// A single fill applied to every series.
    pub all_series: Option<Fill>,
    /// Individual fills in document order, limited to the available series.
    pub series: Vec<Fill>,
    /// Chart-space corner rounding.
    pub rounded: Option<bool>,
    /// Built-in chart style, or `Some(None)` to clear it.
    pub style: Option<Option<u32>>,
    /// Elevation in degrees.
    pub rotate_x: Option<i16>,
    /// Rotation in degrees.
    pub rotate_y: Option<u16>,
    /// Perspective in half degrees.
    pub perspective: Option<u8>,
    /// Chart and group plot settings to apply in order.
    pub plot_options: Vec<PlotChange>,
}

// These fragments are retained by the chart reader. Project just the
// requested children, skipping unrelated effects, extensions and runs.
fn child<'a>(reader: &mut NsReader<&'a [u8]>, names: &[&[u8]]) -> Option<BytesStart<'a>> {
    loop {
        match reader.read_resolved_event().ok()? {
            (ns, Event::Start(e)) => {
                if names
                    .iter()
                    .any(|name| is_drawingml_name(&ns, e.name(), name))
                {
                    return Some(e);
                }
                reader.read_to_end(e.name()).ok()?;
            },
            (_, Event::End(_) | Event::Eof) => return None,
            _ => {},
        }
    }
}

fn fragment(xml: &[u8]) -> Option<NsReader<&[u8]>> {
    let mut reader = NsReader::from_reader(xml);
    reader.config_mut().expand_empty_elements = true;
    loop {
        match reader.read_event().ok()? {
            Event::Start(_) => return Some(reader),
            Event::Eof => return None,
            _ => {},
        }
    }
}

// Read a solid fill or gradient stop through its closing tag.
fn color(reader: &mut NsReader<&[u8]>, plain: bool) -> Option<Color> {
    let mut result = None;
    while let Some(e) = child(reader, &[b"srgbClr", b"schemeClr"]) {
        // Font properties expose only unmodified colors. Fill tokens
        // identify their base color even when it carries transformations.
        let content = *reader.get_ref();
        let span = reader.read_to_end(e.name()).ok()?;
        if plain
            && !content
                .get(..usize::try_from(span.end - span.start).ok()?)?
                .trim_ascii()
                .is_empty()
        {
            continue;
        }
        if let Some(value) = attribute(&e, b"val", reader.decoder()).ok()? {
            result = if e.local_name().as_ref() == b"srgbClr" {
                Rgb::parse(value.trim()).ok().map(Color::Rgb)
            } else {
                Scheme::from_token(value.trim()).map(Color::Scheme)
            };
        }
    }
    result
}

/// A gradient stop position and optional opacity, both in thousandths of a percent.
pub type Stop = (u32, Option<u32>);

/// Project a shape color into the gradient's base color and explicit alpha.
pub type StopColor = fn(&crate::color::Value) -> Option<(Color, Option<u32>)>;

impl Fill {
    pub(super) fn read(shape: &crate::chart::ShapeProperties) -> Option<Self> {
        let mut r = fragment(shape.as_xml())?;
        match child(&mut r, &[b"noFill", b"solidFill", b"gradFill"])?
            .local_name()
            .as_ref()
        {
            b"noFill" => Some(Self::None),
            b"solidFill" => color(&mut r, false).map(Self::Solid),
            _ => Self::read_linear(&mut r, None),
        }
    }

    /// Read a linear fill after its opening tag, optionally retaining stop positions
    /// in thousandths of a percent. Empty elements must be expanded.
    pub fn read_linear(
        r: &mut NsReader<&[u8]>,
        stops: Option<(&mut Vec<Stop>, StopColor)>,
    ) -> Option<Self> {
        let complete = stops.is_some();
        let (fill, scaled) = Self::read_linear_with_scale(r, stops)?;
        (!complete || scaled).then_some(fill)
    }

    /// Like [`Self::read_linear`], retaining whether the gradient angle
    /// scales with the bounding box. A summary without stops ignores scaling.
    pub fn read_linear_with_scale(
        r: &mut NsReader<&[u8]>,
        mut stops: Option<(&mut Vec<Stop>, StopColor)>,
    ) -> Option<(Self, bool)> {
        // Chart summaries skip unrelated children. Shape edits need the
        // complete gradient, including the order and opacity of every stop.
        let complete = stops.is_some();
        fn next<'a>(
            name: &[u8],
            r: &mut NsReader<&'a [u8]>,
            complete: bool,
        ) -> Option<Option<BytesStart<'a>>> {
            if complete {
                crate::fill::child(r, name)
            } else {
                Some(child(r, &[name]))
            }
        }
        next(b"gsLst", r, complete)??;
        let mut colors = Vec::new();
        while let Some(stop) = next(b"gs", r, complete)? {
            if let Some((positions, project)) = stops.as_mut() {
                let pos = attribute(&stop, b"pos", r.decoder()).ok()??;
                if positions.len() >= 256 {
                    return None;
                }
                let (c, alpha) = project(&crate::fill::read_color(r)?)?;
                positions.push((
                    crate::lexical::percentage_in(&pos, 0, 100_000).ok()? as u32,
                    alpha,
                ));
                colors.push(c);
                continue;
            }
            colors.push(color(r, false)?);
        }
        let linear = next(b"lin", r, complete)??;
        let angle = attribute(&linear, b"ang", r.decoder())
            .ok()?
            .map(|v| v.trim().parse::<u32>())
            .transpose()
            .ok()?
            .unwrap_or(0);
        let scaled = if complete {
            if colors.len() < 2
                || angle >= 21_600_000
                || angle % 60_000 != 0
                || crate::fill::only_attributes(&linear, &[b"ang", b"scaled"]).is_none()
            {
                return None;
            }
            let scaled = match attribute(&linear, b"scaled", r.decoder()).ok()? {
                Some(s) => crate::lexical::boolean(&s)?,
                None => false,
            };
            crate::fill::end(r)?; // lin
            crate::fill::end(r)?; // gradFill
            scaled
        } else {
            true
        };
        Some((
            Self::Linear(colors, ((angle / 60_000) % 360) as u16),
            scaled,
        ))
    }
}

impl crate::chart::Series {
    /// Shape carrying the series color, including markers on a scatter plot
    /// whose connecting line has no fill.
    #[must_use]
    pub fn color_properties(&self) -> Option<&crate::chart::ShapeProperties> {
        let shape = self.shape_properties.as_ref()?;
        if self.y_values.is_some()
            && self.bubble_sizes.is_none()
            && let Some(mut r) = fragment(shape.as_xml())
            && child(&mut r, &[b"ln"]).is_some()
            && child(&mut r, &[b"noFill"]).is_some()
        {
            return self.marker_shape_properties.as_ref();
        }
        Some(shape)
    }
}

impl crate::chart::Lines {
    /// The solid outline of a drop line or high-low line.
    #[must_use]
    pub fn stroke(&self) -> Option<Border> {
        let mut reader = fragment(self.shape_properties.as_ref()?.as_xml())?;
        let line = child(&mut reader, &[b"ln"])?;
        let width = attribute(&line, b"w", reader.decoder())
            .ok()?
            .map(|w| w.parse())
            .transpose()
            .ok()?
            .unwrap_or(9525);
        child(&mut reader, &[b"solidFill"])?;
        let color = color(&mut reader, true)?;
        let dash = child(&mut reader, &[b"prstDash"])
            .and_then(|e| attribute(&e, b"val", reader.decoder()).ok()??.parse().ok());
        Some(Border { color, width, dash })
    }

    /// The solid RGB fill of an up or down bar.
    #[must_use]
    pub fn fill_color(&self) -> Option<Rgb> {
        let mut reader = fragment(self.shape_properties.as_ref()?.as_xml())?;
        child(&mut reader, &[b"solidFill"])?;
        match color(&mut reader, true)? {
            Color::Rgb(rgb) => Some(rgb),
            Color::Scheme(_) => None,
        }
    }
}

impl Font {
    /// Read the paragraph defaults and first run of chart text.
    #[doc(hidden)]
    pub fn read(text: &crate::chart::TextProperties) -> Option<Self> {
        Self::paragraph(&mut fragment(text.as_xml())?)
    }

    pub(in crate::chart) fn paragraph(reader: &mut NsReader<&[u8]>) -> Option<Self> {
        reader.config_mut().expand_empty_elements = true;
        child(reader, &[b"p"])?;
        let mut font = Self::default();
        // The first run inherits any unspecified values from the paragraph.
        while let Some(part) = child(reader, &[b"pPr", b"r", b"fld"]) {
            let default = part.local_name().as_ref() == b"pPr";
            let name = if default {
                b"defRPr".as_slice()
            } else {
                b"rPr"
            };
            if let Some(run) = child(reader, &[name]) {
                let decoder = reader.decoder();
                if let Some(size) = attribute(&run, b"sz", decoder).ok()? {
                    font.size = size.parse().ok().or(font.size);
                }
                if let Some(bold) = attribute(&run, b"b", decoder).ok()? {
                    font.bold = crate::lexical::boolean(&bold).or(font.bold);
                }
                while let Some(prop) = child(reader, &[b"solidFill", b"latin"]) {
                    if prop.local_name().as_ref() == b"latin" {
                        font.name = attribute(&prop, b"typeface", decoder).ok()?.or(font.name);
                        reader.read_to_end(prop.name()).ok()?;
                    } else {
                        font.color = color(reader, true).or(font.color);
                    }
                }
                reader.read_to_end(part.name()).ok()?;
            }
            if !default {
                break;
            }
        }
        Some(font)
    }

    /// Read the default run and record whether the chart specifies corner rounding.
    /// The chart model retains the value of the flag but defaults it when absent.
    #[must_use]
    pub fn chart_header(xml: &[u8]) -> (Option<Self>, bool) {
        let mut has_rounding = false;
        let font = Self::rich_title(xml, &mut has_rounding);
        (font, has_rounding)
    }

    fn rich_title(xml: &[u8], has_rounding: &mut bool) -> Option<Self> {
        let mut reader = NsReader::from_reader(xml);
        for tag in [b"chartSpace".as_slice(), b"chart", b"title", b"tx", b"rich"] {
            loop {
                match reader.read_resolved_event().ok()? {
                    (ns, Event::Start(e)) if is_drawingml_chart_name(&ns, e.name(), tag) => {
                        if tag == b"rich" {
                            return Self::paragraph(&mut reader);
                        }
                        break;
                    },
                    (ns, Event::Empty(e))
                        if tag == b"chart"
                            && is_drawingml_chart_name(&ns, e.name(), b"roundedCorners") =>
                    {
                        *has_rounding = true;
                    },
                    (ns, Event::Start(e)) => {
                        if tag == b"chart"
                            && is_drawingml_chart_name(&ns, e.name(), b"roundedCorners")
                        {
                            *has_rounding = true;
                        }
                        if e.local_name().as_ref() == b"plotArea" {
                            return None;
                        }
                        reader.read_to_end(e.name()).ok()?;
                    },
                    (_, Event::End(_) | Event::Eof) => return None,
                    _ => {},
                }
            }
        }
        None
    }
}
