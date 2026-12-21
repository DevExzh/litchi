//! Chart formatting shared by chart authoring and edits of existing parts.

use crate::color::{Rgb, Scheme};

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
}

impl Font {
    pub(super) fn read(xml: &[u8], scope: quick_xml::name::NamespaceResolver) -> Option<Self> {
        use crate::text::body::reader;
        // A producer's spelling of an unrelated text attribute must not hide the font.
        let paragraphs =
            reader::paragraphs_for_display(xml, scope, reader::Limits::DEFAULT).ok()?;
        let p = paragraphs.first()?;
        let mut font = Self::default();
        for props in [
            p.properties.default_run.as_deref(),
            p.runs.first().map(|r| &r.properties),
        ]
        .into_iter()
        .flatten()
        {
            font.size = props.size.or(font.size);
            font.bold = props.bold.or(font.bold);
            if let Some(latin) = &props.latin {
                font.name = Some(latin.typeface.clone())
            }
            if let Some(c) = props.color() {
                font.color = c
                    .as_rgb()
                    .map(Color::Rgb)
                    .or_else(|| c.as_scheme().map(Color::Scheme))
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
        use litchi_ooxml_common::xml::is_drawingml_chart_name;
        use quick_xml::{events::Event, reader::NsReader};
        let mut reader = NsReader::from_reader(xml);
        let origin = litchi_core::xml::ReaderOrigin::of(xml);
        for tag in [b"chartSpace".as_slice(), b"chart", b"title", b"tx", b"rich"] {
            loop {
                let start = origin.offset(reader.buffer_position())?;
                match reader.read_resolved_event().ok()? {
                    (ns, Event::Start(e)) if is_drawingml_chart_name(&ns, e.name(), tag) => {
                        if tag == b"rich" {
                            let scope = reader.resolver().clone();
                            reader.read_to_end(e.name()).ok()?;
                            let end = origin.offset(reader.buffer_position())?;
                            return Self::read(xml.get(start..end)?, scope);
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
