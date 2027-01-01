//! ChartEx stores the chart and plot paints in separate `cx:spPr` elements.
use std::fmt::Write as _;

use super::{BoundedXml, Node, Result, Spec, TextSettings};
use crate::chart::edit::formatting::{Area, Border, Color, Fill};
use crate::color::{Rgb, Scheme};

/// Formatting of an extended chart and its plot.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Settings {
    /// Title and axis text.
    pub text: TextSettings,
    /// The chart space, including the margins.
    pub chart: Area,
    /// The plot within the axes.
    pub plot: Area,
    adjusted: [Adjusted; 2],
    /// Whether the category and primary value axes are hidden, in that order.
    pub hidden: [bool; 2],
    /// Whether Excel takes the value axis format from the source cells.
    pub linked_number_format: bool,
    /// Category and value axis titles whose text depends on a formula or multiple runs.
    pub fixed_titles: [bool; 2],
    /// A linked axis title has no text run that can be styled without replacing its formula.
    pub linked_axis_without_run: bool,
    // Positive finite values have a unique bit representation, preserving Eq.
    minor_unit: Option<u64>,
    /// The title follows a cell formula and cannot safely be replaced by a literal run.
    pub linked_title: bool,
    /// The title's display run disagrees with its cached text.
    pub stale_title: bool,
}

// The public fill and border strings project only base colours. A write
// of that string removes any transforms and restores regular gradient stops.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
struct Adjusted {
    fill: bool,
    border: bool,
}

impl Settings {
    /// The explicit spacing between minor ticks on the primary value axis.
    pub fn minor_unit(&self) -> Option<f64> {
        self.minor_unit.map(f64::from_bits)
    }

    /// Set the spacing between minor ticks on the primary value axis.
    ///
    /// # Errors
    /// Returns an error if the interval is not finite and positive.
    pub fn set_minor_unit(&mut self, unit: f64) -> Result<()> {
        if !unit.is_finite() || unit <= 0.0 {
            return Err(crate::Error::Invalid(
                "the minor unit must be positive".into(),
            ));
        }
        self.minor_unit = Some(unit.to_bits());
        Ok(())
    }

    /// Drop assignments that exactly match the stored chart and plot paints.
    pub fn retain_area_changes(&self, chart: &mut Area, plot: &mut Area) {
        for ((area, stored), adjusted) in [(chart, &self.chart), (plot, &self.plot)]
            .into_iter()
            .zip(self.adjusted)
        {
            if !adjusted.fill && area.fill == stored.fill {
                area.fill = None;
            }
            if !adjusted.border && area.border == stored.border {
                area.border = None;
            }
        }
    }
}

impl Spec {
    /// Explicit text and area settings on a ChartEx part.
    #[must_use]
    pub fn extended_settings(&self) -> Option<&Settings> {
        self.extended.as_deref()
    }

    /// Set the formatting written for an extended chart.
    pub fn extended_settings_mut(&mut self) -> &mut Settings {
        self.extended.get_or_insert_default()
    }
}

// Excel preserves spPr on plotArea, but displays the paint on the
// plotSurface that precedes the series in plotAreaRegion.
pub(super) fn write_plot(xml: &mut BoundedXml, plot: &Area) -> Result<()> {
    if *plot != Area::default() {
        xml.push_str("<cx:plotSurface>");
        write(xml, plot)?;
        xml.push_str("</cx:plotSurface>");
    }
    Ok(())
}

pub(super) fn write(xml: &mut BoundedXml, area: &Area) -> Result<()> {
    if area.fill.is_none() && area.border.is_none() {
        return Ok(());
    }
    xml.push_str("<cx:spPr>");
    if let Some(fill) = &area.fill {
        xml.push_str(&fill.drawing_xml(super::DRAWING_NS, None)?);
    }
    match area.border {
        Some(Some(line)) => {
            if line.width > 20_116_800 {
                return Err(crate::Error::Invalid("invalid chart border width".into()));
            }
            let _ = write!(
                xml,
                r#"<a:ln w="{}"><a:solidFill>{}</a:solidFill>"#,
                line.width,
                crate::fill::color_xml(b"a", line.color, false)
            );
            if let Some(dash) = line.dash {
                let _ = write!(xml, r#"<a:prstDash val="{dash}"/>"#);
            }
            xml.push_str("</a:ln>");
        },
        Some(None) => xml.push_str("<a:ln><a:noFill/></a:ln>"),
        None => {},
    }
    xml.push_str("</cx:spPr>");
    Ok(())
}

pub(super) fn plain_color(node: &Node) -> Option<Color> {
    let mut adjusted = false;
    let color = color(node, &mut adjusted)?;
    (!adjusted).then_some(color)
}

fn color(node: &Node, adjusted: &mut bool) -> Option<Color> {
    let clr = node
        .drawing_child("srgbClr")
        .or_else(|| node.drawing_child("schemeClr"))?;
    *adjusted |= !clr.children.is_empty();
    let value = clr.attribute("val")?;
    if clr.name == "srgbClr" {
        Rgb::parse(value).ok().map(Color::Rgb)
    } else {
        Scheme::from_token(value).map(Color::Scheme)
    }
}

fn fill(shape: &Node, adjusted: &mut bool) -> Option<Fill> {
    if shape.drawing_child("noFill").is_some() {
        return Some(Fill::None);
    }
    if let Some(solid) = shape.drawing_child("solidFill") {
        return color(solid, adjusted).map(Fill::Solid);
    }
    let gradient = shape.drawing_child("gradFill")?;
    let linear = gradient.drawing_child("lin")?;
    let angle = linear.attribute("ang").unwrap_or("0").parse::<u32>().ok()?;
    *adjusted |= angle >= 21_600_000
        || !angle.is_multiple_of(60_000)
        || !matches!(linear.attribute("scaled"), Some("1" | "true"))
        || gradient.drawing_child("path").is_some()
        || gradient.drawing_child("tileRect").is_some()
        || gradient.attribute("flip").is_some_and(|v| v != "none");
    let stops = gradient
        .drawing_child("gsLst")?
        .children
        .iter()
        .filter(|n| n.drawing && n.name == "gs")
        .take(257);
    let count = stops.clone().count();
    if !(2..=256).contains(&count) {
        return None;
    }
    let mut colors = Vec::with_capacity(count);
    for (i, stop) in stops.enumerate() {
        let position = stop
            .attribute("pos")
            .and_then(|v| crate::lexical::percentage_in(v, 0, 100_000).ok());
        *adjusted |= position != Some((i * 100_000 / (count - 1)) as i32);
        colors.push(color(stop, adjusted)?);
    }
    Some(Fill::Linear(colors, ((angle / 60_000) % 360) as u16))
}

fn border(line: &Node, adjusted: &mut bool) -> Option<Option<Border>> {
    if line.drawing_child("noFill").is_some() {
        return Some(None);
    }
    let color = color(line.drawing_child("solidFill")?, adjusted)?;
    let width = line.attribute("w").unwrap_or("9525").parse().ok()?;
    let dash = line
        .drawing_child("prstDash")
        .and_then(|n| n.attribute("val")?.parse().ok());
    (width <= 20_116_800).then_some(Some(Border { color, width, dash }))
}

pub(super) fn read(spec: &mut Spec, root: &Node, region: &Node) {
    let paint = |shape: &Node, adjusted: &mut Adjusted| Area {
        fill: fill(shape, &mut adjusted.fill),
        border: shape
            .drawing_child("ln")
            .and_then(|line| border(line, &mut adjusted.border)),
    };
    if let Some(shape) = root.child("spPr") {
        let settings = spec.extended_settings_mut();
        settings.chart = paint(shape, &mut settings.adjusted[0]);
    }
    if let Some(shape) = region.child("plotSurface").and_then(|s| s.child("spPr")) {
        let settings = spec.extended_settings_mut();
        settings.plot = paint(shape, &mut settings.adjusted[1]);
    }
}
