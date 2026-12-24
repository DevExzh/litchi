//! ChartEx title and tick-label defaults, in the order required by CT_Axis.
use std::fmt::Write as _;

use super::{BoundedXml, Escaped, Node, Spec};
use crate::chart::authoring::{Line, line_xml};
use crate::chart::edit::formatting::{Color, Font};
use crate::color::{Rgb, Scheme};
use crate::text::TextSize;

/// Text defaults shared by an extended chart's authored axes and title.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct TextSettings {
    /// Chart title character properties.
    pub title: Font,
    /// Tick label character properties.
    pub axis: Font,
    /// Explicit number format of the value axis.
    pub number_format: Option<String>,
}

impl Spec {
    /// Text defaults of an extended chart, if present.
    #[must_use]
    pub fn extended_text(&self) -> Option<&TextSettings> {
        self.extended_text.as_deref()
    }

    /// Set text defaults for ChartEx output. Classic charts use the chart editor.
    pub fn extended_text_mut(&mut self) -> &mut TextSettings {
        self.extended_text.get_or_insert_default()
    }
}

pub(super) fn write(xml: &mut BoundedXml, font: &Font) {
    if *font == Font::default() {
        return;
    }
    xml.push_str("<cx:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr");
    if let Some(size) = font.size {
        let _ = write!(xml, r#" sz="{}""#, size.get());
    }
    if let Some(bold) = font.bold {
        let _ = write!(xml, r#" b="{}""#, u8::from(bold));
    }
    xml.push_str(">");
    if let Some(color) = font.color {
        xml.push_str("<a:solidFill>");
        xml.push_str(&crate::fill::color_xml(b"a", color, false));
        xml.push_str("</a:solidFill>");
    }
    if let Some(name) = &font.name {
        let _ = write!(xml, r#"<a:latin typeface="{}"/>"#, Escaped(name));
    }
    xml.push_str("</a:defRPr></a:pPr></a:p></cx:txPr>");
}

pub(super) fn end_axis(xml: &mut BoundedXml, spec: &Spec, numeric: bool) {
    xml.push_str("<cx:tickLabels/>");
    if let Some(text) = spec.extended_text() {
        if numeric && let Some(code) = &text.number_format {
            let _ = write!(
                xml,
                r#"<cx:numFmt formatCode="{}" sourceLinked="0"/>"#,
                Escaped(code)
            );
        }
        write(xml, &text.axis);
    }
    xml.push_str("</cx:axis>");
}

fn font(parent: &Node) -> Option<Font> {
    let run = parent
        .child("txPr")?
        .drawing_child("p")?
        .drawing_child("pPr")?
        .drawing_child("defRPr")?;
    let color = run.drawing_child("solidFill").and_then(|fill| {
        if let Some(rgb) = fill.drawing_child("srgbClr") {
            return Rgb::parse(rgb.attribute("val")?).ok().map(Color::Rgb);
        }
        Scheme::from_token(fill.drawing_child("schemeClr")?.attribute("val")?).map(Color::Scheme)
    });
    Some(Font {
        size: run
            .attribute("sz")
            .and_then(|v| TextSize::new(v.parse().ok()?).ok()),
        bold: run.attribute("b").map(|v| matches!(v, "1" | "true")),
        name: run
            .drawing_child("latin")
            .and_then(|n| n.attribute("typeface"))
            .map(str::to_owned),
        color,
    })
}

pub(super) fn read(spec: &mut Spec, chart: &Node, plot: &Node) {
    if let Some(title) = chart.child("title").and_then(font) {
        spec.extended_text_mut().title = title;
    }
    let mut axes = plot.all("axis");
    if let Some(first) = axes.next().and_then(font)
        && axes.all(|a| font(a).as_ref() == Some(&first))
    {
        spec.extended_text_mut().axis = first;
    }
    if let Some(code) = plot
        .all("axis")
        .find(|a| a.child("valScaling").is_some() && a.child("units").is_none())
        .and_then(|a| a.child("numFmt"))
        .and_then(|n| n.attribute("formatCode"))
    {
        spec.extended_text_mut().number_format = Some(code.to_owned());
    }
}

pub(super) fn gridlines(xml: &mut BoundedXml, tag: &str, line: Option<&Line>) {
    if let Some(line) = line {
        let _ = write!(
            xml,
            "<cx:{tag}><cx:spPr>{}</cx:spPr></cx:{tag}>",
            line_xml(line)
        );
    } else {
        let _ = write!(xml, "<cx:{tag}/>");
    }
}

pub(super) fn line(node: &Node) -> Option<Line> {
    let line = node.child("spPr")?.drawing_child("ln")?;
    let color = line
        .drawing_child("solidFill")?
        .drawing_child("srgbClr")?
        .attribute("val")?;
    Some(Line {
        color: Rgb::parse(color).ok()?,
        width: line
            .attribute("w")
            .and_then(|v| v.parse::<u32>().ok())
            .map(|v| f64::from(v) / 12_700.0),
        dash: line
            .drawing_child("prstDash")
            .and_then(|dash| dash.attribute("val")?.parse().ok()),
    })
}
