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

pub(super) fn color(node: &Node) -> Option<Color> {
    if let Some(rgb) = node.drawing_child("srgbClr") {
        return Rgb::parse(rgb.attribute("val")?).ok().map(Color::Rgb);
    }
    Scheme::from_token(node.drawing_child("schemeClr")?.attribute("val")?).map(Color::Scheme)
}

fn fill(shape: &Node) -> Option<Fill> {
    if shape.drawing_child("noFill").is_some() {
        return Some(Fill::None);
    }
    if let Some(solid) = shape.drawing_child("solidFill") {
        return color(solid).map(Fill::Solid);
    }
    let gradient = shape.drawing_child("gradFill")?;
    let angle = gradient
        .drawing_child("lin")?
        .attribute("ang")
        .unwrap_or("0")
        .parse::<u32>()
        .ok()?;
    let colors = gradient
        .drawing_child("gsLst")?
        .children
        .iter()
        .filter(|n| n.drawing && n.name == "gs")
        .take(257)
        .map(color)
        .collect::<Option<Vec<_>>>()?;
    (2..=256)
        .contains(&colors.len())
        .then_some(Fill::Linear(colors, ((angle / 60_000) % 360) as u16))
}

fn border(line: &Node) -> Option<Option<Border>> {
    if line.drawing_child("noFill").is_some() {
        return Some(None);
    }
    let color = color(line.drawing_child("solidFill")?)?;
    let width = line.attribute("w").unwrap_or("9525").parse().ok()?;
    let dash = line
        .drawing_child("prstDash")
        .and_then(|n| n.attribute("val")?.parse().ok());
    (width <= 20_116_800).then_some(Some(Border { color, width, dash }))
}

pub(super) fn read(spec: &mut Spec, root: &Node, region: &Node) {
    let paint = |shape: &Node| Area {
        fill: fill(shape),
        border: shape.drawing_child("ln").and_then(border),
    };
    if let Some(shape) = root.child("spPr") {
        spec.extended_settings_mut().chart = paint(shape);
    }
    if let Some(shape) = region.child("plotSurface").and_then(|s| s.child("spPr")) {
        spec.extended_settings_mut().plot = paint(shape);
    }
}
