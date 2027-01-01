//! OfficeCLI chart text and fill tokens, shared by all chart hosts.
use super::{invalid, read_write, text_value, write_only};
use crate::error::Result;
use crate::node::{Value, spec::PropSpec};
use crate::value::{Base, Color, ColorContext, Length, LengthSpec, Scalar, ValueType};
use litchi_drawingml::chart::edit::formatting::{
    Border, Color as Paint, Fill, Font, Formatting, PlotChange,
};
use litchi_drawingml::color::{Rgb, Scheme};
use litchi_drawingml::text::TextSize;

pub(crate) const NOTE: &str = "Waterfall, funnel, boxWhisker, histogram, pareto, treemap and sunburst support chartFill, plotFill, chartborder, plotborder and title font, size, color and bold. Border readback applies to these extended charts. Waterfall, boxWhisker, histogram and pareto support axis titles, font, visibility, value bounds, units, gridlines and number format. Funnel has only a category axis. Office extended charts support literal title and legend position edits. In DOCX and PPTX, chart nodes include Office compatibility frames and expose the chart XML for extraction.";

macro_rules! fields {
    ($($field:ident => $spec:expr),+ $(,)?) => {
        #[derive(Clone,Copy,Debug,PartialEq,Eq)]
        #[repr(u8)]
        pub(crate) enum Field { $($field),+ }

        pub(super) static ROWS: [(super::FormatKey,PropSpec);51] = [
            $((super::FormatKey::Formatting(Field::$field),$spec)),+
        ];
    }
}

fields! {
    TitleBold => read_write("title.bold", ValueType::Bool),
    TitleColor => read_write("title.color", ValueType::Color(ColorContext::Drawing)),
    TitleFont => read_write("title.font", ValueType::Text),
    TitleSize => read_write("title.size", ValueType::Length(LengthSpec::FONT_SIZE)),
    TitleOverlay => read_write("title.overlay", ValueType::Bool),
    LegendFont => read_write("legendFont", ValueType::Text),
    LabelFont => write_only("labelfont", ValueType::Text),
    LabelSize => read_write("labelFont.size", ValueType::Length(LengthSpec::FONT_SIZE)),
    LabelColor => read_write("labelFont.color", ValueType::Text),
    LabelBold => read_write("labelFont.bold", ValueType::Bool),
    LabelName => read_write("labelFont.name", ValueType::Text),
    ChartFill => read_write("chartFill", ValueType::Text),
    PlotFill => read_write("plotFill", ValueType::Text),
    ChartAreaFill => write_only("chartareafill", ValueType::Text),
    AreaFill => write_only("areafill", ValueType::Text),
    Gradient => read_write("gradient", ValueType::Text),
    Gradients => write_only("gradients", ValueType::Text),
    ChartBorder => read_write("chartborder", ValueType::Text),
    PlotBorder => read_write("plotborder", ValueType::Text),
    RoundedCorners => read_write("roundedCorners", ValueType::Bool),
    Style => read_write("style", ValueType::Text),
    Perspective => read_write("view3d.perspective", ValueType::Int),
    RotateX => read_write("view3d.rotateX", ValueType::Int),
    RotateY => read_write("view3d.rotateY", ValueType::Int),
    Blanks => read_write("dispBlanksAs", ValueType::Text),
    VisibleOnly => read_write("plotvisonly", ValueType::Bool),
    DataTable => read_write("dataTable", ValueType::Bool),
    DropLines => read_write("droplines", ValueType::Text),
    HighLowLines => read_write("hilowlines", ValueType::Text),
    UpDownBars => read_write("updownbars", ValueType::Text),
    SeriesLines => read_write("serlines", ValueType::Text),
    LeaderLines => read_write("leaderlines", ValueType::Bool),
    GapDepth => read_write("gapdepth", ValueType::Int),
    Shape => read_write("shape", ValueType::Text),
    BubbleScale => read_write("bubbleScale", ValueType::Int),
    ShowNegative => read_write("shownegbubbles", ValueType::Bool),
    Size => read_write("sizerepresents", ValueType::Text),
    PlotX => read_write("plotArea.x", ValueType::Number),
    PlotY => read_write("plotArea.y", ValueType::Number),
    PlotW => read_write("plotArea.w", ValueType::Number),
    PlotH => read_write("plotArea.h", ValueType::Number),
    LegendX => read_write("legend.x", ValueType::Number),
    LegendY => read_write("legend.y", ValueType::Number),
    LegendW => read_write("legend.w", ValueType::Number),
    LegendH => read_write("legend.h", ValueType::Number),
    TitleX => read_write("title.x", ValueType::Number),
    TitleY => read_write("title.y", ValueType::Number),
    PlotLayout => read_write("plotLayout", ValueType::Text),
    TitleLayout => read_write("titleLayout", ValueType::Text),
    LegendLayout => read_write("legendLayout", ValueType::Text),
    PlotTarget => PropSpec::new("plotArea.layoutTarget", ValueType::Text),
}

impl Field {
    pub(super) fn is_plot(self) -> bool {
        self as u8 >= Self::Blanks as u8 && !self.is_layout()
    }

    pub(super) fn name(self) -> &'static str {
        super::FORMAT_PROPS[super::TEXT_START + self as usize]
            .1
            .name
    }
}

/// Resolve an alias to the shared series, axis and formatting index used by [`super::extra`].
pub(crate) fn extra_alias(key: &str) -> Option<usize> {
    static ALIASES: [(&str, Field); 12] = [
        ("legend.font", Field::LegendFont),
        ("gradientfill", Field::Gradient),
        ("titleoverlay", Field::TitleOverlay),
        ("area.fill", Field::AreaFill),
        ("chartarea.border", Field::ChartBorder),
        ("plotareafill", Field::PlotFill),
        ("plotarea.border", Field::PlotBorder),
        ("styleid", Field::Style),
        ("plotvisibleonly", Field::VisibleOnly),
        ("serieslines", Field::SeriesLines),
        ("showleaderlines", Field::LeaderLines),
        ("barshape", Field::Shape),
    ];
    ALIASES
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(key))
        .map(|(_, field)| super::SERIES_AND_AXIS.len() + *field as usize)
}

pub(crate) fn paint(c: Color) -> Option<Paint> {
    if !c.transforms().is_empty() {
        return None;
    }
    match c.base() {
        Base::Rgb(v) if v.is_opaque() => Some(Paint::Rgb(Rgb::new(v.red(), v.green(), v.blue()))),
        Base::Scheme(s) => Scheme::from_token(s.drawing_token()).map(Paint::Scheme),
        _ => None,
    }
}

pub(in crate::format) fn color(text: &str) -> Option<Paint> {
    paint(Color::parse(text.trim(), ColorContext::Drawing).ok()?)
}

fn size(points: f64) -> Option<TextSize> {
    TextSize::new((points * 100.0).round() as u32).ok()
}

fn font_name(name: &str) -> Option<String> {
    (!name.is_empty() && name.len() <= 255 && !name.chars().any(char::is_control))
        .then(|| name.to_owned())
}

fn font(text: &str) -> Option<Font> {
    let mut font = Font::default();
    let mut parts = text.split(':').map(str::trim);
    let first = parts.next()?;
    if !first.is_empty() {
        let points = if let Some((name, size)) = first.rsplit_once('-') {
            font.name = Some(font_name(name)?);
            size
        } else {
            first
        };
        font.size = Some(size(points.trim_end_matches("pt").parse().ok()?)?);
    }
    if let Some(rgb) = parts.next().filter(|s| !s.is_empty()) {
        font.color = Some(color(rgb)?);
    }
    if let Some(slot) = parts.next().filter(|s| !s.is_empty()) {
        if let Ok(b) = crate::value::parse_bool(slot) {
            font.bold = Some(b)
        } else {
            font.name = Some(font_name(slot)?)
        }
    }
    if let Some(name) = parts.next() {
        font.name = Some(font_name(name)?);
    }
    (font != Font::default() && parts.next().is_none()).then_some(font)
}

pub(crate) fn fill(text: &str, gradient: bool) -> Option<Fill> {
    if !gradient {
        if text.eq_ignore_ascii_case("none") {
            return Some(Fill::None);
        }
        if let Some(c) = color(text) {
            return Some(Fill::Solid(c));
        }
    }
    let (stops, angle) = text.rsplit_once(':').unwrap_or((text, "0"));
    let angle = angle.parse::<i32>().ok()?.rem_euclid(360) as u16;
    let colors = stops
        .split('-')
        .take(257)
        .map(color)
        .collect::<Option<Vec<_>>>()?;
    (2..=256)
        .contains(&colors.len())
        .then_some(Fill::Linear(colors, angle))
}

pub(super) fn border(text: &str, field: Field) -> Option<Border> {
    use litchi_drawingml::line::PresetDash;
    let mut parts = text.split(':');
    let color = color(parts.next()?)?;
    let width = parts
        .next()
        .unwrap_or("0.75")
        .trim()
        .trim_end_matches("pt")
        .parse::<f64>()
        .ok()?;
    let dash = match parts
        .next()
        .map(str::trim)
        .map(str::to_ascii_lowercase)
        .as_deref()
    {
        None => None,
        // Plot strokes expose the exact DrawingML preset. Area borders
        // keep their existing short aliases for the system presets.
        Some("dot") if !field.is_plot() => Some(PresetDash::SystemDot),
        Some("dash") if !field.is_plot() => Some(PresetDash::SystemDash),
        Some("dashdot") if !field.is_plot() => Some(PresetDash::SystemDashDot),
        Some("dashdotdot") => Some(PresetDash::SystemDashDotDot),
        Some("longdash") => Some(PresetDash::LargeDash),
        Some("longdashdot") => Some(PresetDash::LargeDashDot),
        Some("longdashdotdot") => Some(PresetDash::LargeDashDotDot),
        Some(token) => Some(PresetDash::from_token_ignore_case(token)?),
    };
    (parts.next().is_none() && (0.0..=1584.0).contains(&width)).then_some(Border {
        color,
        width: (width * 12_700.).round() as u32,
        dash,
    })
}

#[derive(Debug, Default)]
pub(crate) struct Changes {
    pub(crate) format: Formatting,
    /// A chart-wide palette does not select an individual worksheet series.
    pub(super) slices: Vec<super::Argb>,
    pub(super) gap: Option<u32>,
    pub(super) labels: Option<super::Labels>,
    pub(super) vary: Option<bool>,
    assigned: u64,
    pub(super) layouts: Option<Box<super::layout::Changes>>,
    plots: Vec<(Field, PlotChange)>,
}

impl Changes {
    pub(super) fn mark_legend_layout(&mut self) {
        self.assigned |= 1 << Field::LegendLayout as u8;
    }

    pub(super) fn only_layouts(&self) -> bool {
        self.assigned != 0 && self.assigned.trailing_zeros() >= Field::PlotX as u32
    }

    pub(crate) fn property(&self) -> &'static str {
        super::FORMAT_PROPS[super::TEXT_START + self.assigned.trailing_zeros() as usize]
            .1
            .name
    }

    pub(super) fn check_spec(&mut self, spec: &mut super::Spec) -> Result<()> {
        if let Some(mut layouts) = self.layouts.take() {
            super::layout::prepare(&mut layouts, None)?;
            spec.set_layouts(layouts.set);
        }
        for &(field, change) in &self.plots {
            super::plot::check_spec(field, change, spec)?;
            if change != PlotChange::LeaderLines(false) {
                self.format.plot_options.push(change);
            }
        }
        self.check(
            spec.title().is_some(),
            spec.legend().is_some(),
            spec.variant().three_d,
            false,
        )
    }

    // Compare all settings with the original labels and series before an edit
    // can change their defaults or add formatting containers.
    pub(super) fn prepare_plot(&mut self, chart: &super::Chart) -> Result<()> {
        if let Some(layouts) = &mut self.layouts {
            super::layout::prepare(layouts, Some(chart))?;
        }
        for &(field, change) in &self.plots {
            if super::plot::needs_change(field, change, chart)? {
                self.format.plot_options.push(change);
            } else {
                self.assigned &= !(1 << field as u8);
            }
        }
        Ok(())
    }

    pub(crate) fn is_empty(&self) -> bool {
        self.assigned == 0
    }

    pub(crate) fn check_chart(
        &self,
        chart: &super::Chart,
        title: bool,
        legend: bool,
    ) -> Result<()> {
        use super::TypeGroup;
        let groups = &chart.plot_area.type_groups;
        self.check(
            title,
            legend,
            groups.iter().any(|g| {
                matches!(
                    g,
                    TypeGroup::Bar3D(_)
                        | TypeGroup::Area3D(_)
                        | TypeGroup::Line3D(_)
                        | TypeGroup::Pie3D(_)
                        | TypeGroup::Surface3D(_)
                )
            }),
            groups
                .iter()
                .any(|g| matches!(g, TypeGroup::Surface(_) | TypeGroup::Surface3D(_))),
        )
    }

    fn check(&self, title: bool, legend: bool, three_d: bool, surface: bool) -> Result<()> {
        for &(key, prop) in &super::FORMAT_PROPS[super::TEXT_START..] {
            let super::FormatKey::Formatting(field) = key else {
                continue;
            };
            if self.assigned & (1 << field as u8) == 0 {
                continue;
            }
            let message = match field {
                Field::TitleBold
                | Field::TitleSize
                | Field::TitleColor
                | Field::TitleFont
                | Field::TitleOverlay
                | Field::TitleLayout
                | Field::TitleX
                | Field::TitleY
                    if !title =>
                {
                    "formatting requires a chart title"
                },
                Field::LegendFont
                | Field::LegendLayout
                | Field::LegendX
                | Field::LegendY
                | Field::LegendW
                | Field::LegendH
                    if !legend =>
                {
                    "formatting requires a chart legend"
                },
                Field::LabelFont
                | Field::LabelName
                | Field::LabelSize
                | Field::LabelColor
                | Field::LabelBold
                    if surface =>
                {
                    "surface charts do not have data labels"
                },
                Field::Perspective | Field::RotateX | Field::RotateY if !three_d => {
                    "view settings require a 3D chart"
                },
                _ => continue,
            };
            return Err(super::admission::unsupported(prop.name, message));
        }
        Ok(())
    }
}

// Preserve the distinction between an invalid token and a well-formed
// color that cannot be represented by the chart paint model.
fn unsupported_color(key: Field, value: Option<Scalar<'_>>) -> bool {
    let color = match (key, value) {
        (Field::TitleColor, Some(Scalar::Color(c))) => return paint(c).is_none(),
        (Field::ChartFill | Field::ChartAreaFill | Field::PlotFill, Some(Scalar::Text(s))) => s,
        (Field::ChartBorder | Field::PlotBorder, Some(Scalar::Text(s))) => {
            if let Some((c, stroke)) = s.trim().split_once(':') {
                if border(&format!("000000:{stroke}"), key).is_none() {
                    return false;
                }
                c
            } else {
                s
            }
        },
        _ => return false,
    };
    Color::parse(color.trim(), ColorContext::Drawing).is_ok_and(|c| paint(c).is_none())
}

pub(crate) fn assign(
    change: &mut Changes,
    key: Field,
    value: Option<Scalar<'_>>,
    extended: bool,
) -> Result<()> {
    change.assigned |= 1 << key as u8;
    let f = &mut change.format;
    let bad = || {
        if extended && unsupported_color(key, value) {
            super::admission::unsupported(
                key.name(),
                "extended chart formatting requires an opaque color without transformations",
            )
        } else {
            invalid("invalid chart formatting value", key.name())
        }
    };
    let text = match value {
        Some(Scalar::Text(s)) => super::bounded(s, key.name())?.trim(),
        _ => "",
    };
    let flag = matches!(value, Some(Scalar::Bool(true)));
    let number = match value {
        Some(Scalar::Number(n)) => n,
        Some(Scalar::Int(n)) => n as f64,
        _ => 0.0,
    };
    match key {
        Field::TitleBold => f.title.bold = Some(flag),
        Field::TitleColor => {
            if let Some(Scalar::Color(c)) = value {
                f.title.color = Some(paint(c).ok_or_else(bad)?);
            }
        },
        Field::TitleFont => f.title.name = Some(font_name(text).ok_or_else(bad)?),
        Field::TitleSize => {
            if let Some(Scalar::Length(n)) = value {
                f.title.size = Some(size(n.points()).ok_or_else(bad)?);
            }
        },
        Field::TitleOverlay => f.overlay = Some(flag),
        Field::LegendFont => f.legend = font(text).ok_or_else(bad)?,
        Field::LabelFont => f.labels = font(text).ok_or_else(bad)?,
        Field::LabelSize => {
            if let Some(Scalar::Length(n)) = value {
                f.labels.size = Some(size(n.points()).ok_or_else(bad)?);
            }
        },
        Field::LabelColor => f.labels.color = Some(color(text).ok_or_else(bad)?),
        Field::LabelBold => f.labels.bold = Some(flag),
        Field::LabelName => f.labels.name = Some(font_name(text).ok_or_else(bad)?),
        Field::ChartFill | Field::ChartAreaFill => {
            f.chart.fill = Some(fill(text, false).ok_or_else(bad)?)
        },
        Field::PlotFill => f.plot.fill = Some(fill(text, false).ok_or_else(bad)?),
        Field::Gradient | Field::AreaFill => {
            f.all_series = Some(fill(text, key == Field::Gradient).ok_or_else(bad)?)
        },
        Field::Gradients => {
            f.series = text
                .split(';')
                .map(|v| fill(v.trim(), true).ok_or_else(bad))
                .collect::<Result<_>>()?
        },
        Field::PlotBorder | Field::ChartBorder => {
            let border = if text.eq_ignore_ascii_case("none") {
                None
            } else {
                Some(border(text, key).ok_or_else(bad)?)
            };
            if key == Field::PlotBorder {
                f.plot.border = Some(border)
            } else {
                f.chart.border = Some(border)
            }
        },
        Field::RoundedCorners => f.rounded = Some(flag),
        Field::Style => {
            f.style = Some(if text.eq_ignore_ascii_case("none") {
                None
            } else {
                Some(
                    text.parse()
                        .ok()
                        .filter(|n| (1..=48).contains(n))
                        .ok_or_else(bad)?,
                )
            })
        },
        Field::Perspective if (0.0..=240.).contains(&number) => f.perspective = Some(number as u8),
        Field::RotateX if (-90.0..=90.).contains(&number) => f.rotate_x = Some(number as i16),
        Field::RotateY if (0.0..=359.).contains(&number) => f.rotate_y = Some(number as u16),
        field if field.is_layout() => {
            super::layout::assign(change.layouts.get_or_insert_default(), field, value, text)?;
        },
        field if field.is_plot() => {
            let option = super::plot::parse(field, text, flag, number)?;
            if let Some((_, old)) = change.plots.iter_mut().find(|(k, _)| *k == field) {
                *old = option;
            } else {
                change.plots.push((field, option));
            }
        },
        _ => return Err(bad()),
    }
    Ok(())
}

pub(in crate::format) fn color_name(c: Paint) -> String {
    match c {
        Paint::Rgb(c) => format!("#{c}"),
        Paint::Scheme(s) => s.token().to_owned(),
    }
}

pub(super) fn fill_name(fill: &Fill) -> String {
    match fill {
        Fill::None => "none".into(),
        Fill::Solid(c) => color_name(*c),
        Fill::Linear(colors, angle) => {
            let colors = colors
                .iter()
                .map(|c| color_name(*c).trim_start_matches('#').to_owned())
                .collect::<Vec<_>>()
                .join("-");
            format!("{colors}:{angle}")
        },
    }
}

pub(super) fn title(f: &Font, key: Field) -> Option<Value<'static>> {
    Some(match key {
        Field::TitleBold => Value::Bool(f.bold?),
        Field::TitleColor => {
            Value::Color(Color::parse(&color_name(f.color?), ColorContext::Drawing).ok()?)
        },
        Field::TitleFont => text_value(f.name.as_ref()?),
        Field::TitleSize => {
            Value::Length(Length::from_centipoints(i32::try_from(f.size?.get()).ok()?))
        },
        _ => return None,
    })
}

pub(super) fn value(f: &Formatting, key: Field) -> Option<Value<'static>> {
    Some(match key {
        Field::TitleBold if f.title.bold != Some(true) => return None,
        Field::TitleBold | Field::TitleColor | Field::TitleSize | Field::TitleFont => {
            return title(&f.title, key);
        },
        Field::LegendFont => font_value(&f.legend)?,
        Field::LabelSize => Value::Length(Length::from_centipoints(
            i32::try_from(f.labels.size?.get()).ok()?,
        )),
        Field::LabelColor => text_value(color_name(f.labels.color?)),
        Field::LabelBold if f.labels.bold == Some(true) => Value::Bool(true),
        Field::LabelName => text_value(f.labels.name.as_ref()?),
        Field::ChartFill => text_value(fill_name(f.chart.fill.as_ref()?)),
        Field::PlotFill => text_value(fill_name(f.plot.fill.as_ref()?)),
        Field::Gradient => text_value(fill_name(
            f.series.iter().find(|s| matches!(s, Fill::Linear(..)))?,
        )),
        _ => return None,
    })
}

pub(super) fn font_value(font: &Font) -> Option<Value<'static>> {
    if *font == Font::default() {
        return None;
    }
    let size = font
        .size
        .map(|n| (f64::from(n.get()) / 100.).to_string())
        .unwrap_or_default();
    let color = font.color.map(color_name).unwrap_or_default();
    let color = color.trim_start_matches('#');
    let name = font.name.as_deref().unwrap_or_default();
    Some(text_value(
        format!("{size}:{color}:{name}").trim_end_matches(':'),
    ))
}
