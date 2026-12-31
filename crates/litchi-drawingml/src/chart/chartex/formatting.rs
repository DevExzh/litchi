//! ChartEx title and tick-label defaults, in the order required by CT_Axis.
use std::fmt::Write as _;

use super::{BoundedXml, Escaped, Node, Spec};
use crate::chart::authoring::{Kind, Line, line_xml};
use crate::chart::edit::formatting::Font;
use crate::color::Rgb;
use crate::text::TextSize;

/// Text defaults shared by an extended chart's authored axes and title.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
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
        Some(&self.extended_settings()?.text)
    }

    /// Set text defaults for ChartEx output. Classic charts use the chart editor.
    pub fn extended_text_mut(&mut self) -> &mut TextSettings {
        &mut self.extended_settings_mut().text
    }
}

/// Excel uses the run's properties in rich titles. Keep the paragraph
/// default in sync so subsequent typing inherits the same style.
pub(super) fn title(xml: &mut BoundedXml, spec: &Spec, chart: bool, value: &str) {
    xml.push_str(if chart {
        r#"<cx:title pos="t" align="ctr" overlay="0">"#
    } else {
        "<cx:title>"
    });
    xml.push_str("<cx:tx><cx:rich><a:bodyPr/><a:p>");
    let font = spec
        .extended_text()
        .map(|text| if chart { &text.title } else { &text.axis })
        .filter(|font| **font != Font::default());
    if let Some(font) = font {
        xml.push_str("<a:pPr><a:defRPr");
        properties(xml, font);
        xml.push_str("</a:defRPr></a:pPr><a:r><a:rPr");
        properties(xml, font);
        xml.push_str("</a:rPr>");
    } else {
        xml.push_str("<a:r>");
    }
    let _ = write!(
        xml,
        "<a:t>{}</a:t></a:r></a:p></cx:rich></cx:tx></cx:title>",
        Escaped(value)
    );
}

fn properties(xml: &mut BoundedXml, font: &Font) {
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
        if text.axis != Font::default() {
            xml.push_str("<cx:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr");
            properties(xml, &text.axis);
            // Office takes the tick label font from the end of the paragraph.
            xml.push_str("</a:defRPr></a:pPr><a:endParaRPr");
            properties(xml, &text.axis);
            xml.push_str("</a:endParaRPr></a:p></cx:txPr>");
        }
    }
    xml.push_str("</cx:axis>");
}

fn font(parent: &Node) -> Option<Font> {
    let body = parent
        .child("tx")
        .and_then(|tx| tx.child("rich"))
        .or_else(|| parent.child("txPr"))?;
    let mut runs = body
        .children
        .iter()
        .filter(|p| p.drawing && p.name == "p")
        .flat_map(|p| {
            let defaults = p
                .drawing_child("pPr")
                .and_then(|n| n.drawing_child("defRPr"));
            let mut text = p
                .children
                .iter()
                .filter(|n| n.drawing && matches!(n.name.as_str(), "r" | "fld"))
                .peekable();
            let empty = text.peek().is_none() && parent.name != "title";
            text.map(move |r| r.drawing_child("rPr").or(defaults))
                .chain(empty.then(|| p.drawing_child("endParaRPr").or(defaults)))
                .map(move |run| run.map(|r| run_font(r, defaults)))
        });
    let mut font = runs.next()??;
    // Comparing only the first run would leave later runs unchanged when
    // the caller sets its value on a title with mixed formatting.
    if parent.name == "title" {
        for next in runs {
            let next = next.unwrap_or_default();
            if next.size != font.size {
                font.size = None;
            }
            if next.bold != font.bold {
                font.bold = None;
            }
            if next.color != font.color {
                font.color = None;
            }
            if next.name != font.name {
                font.name = None;
            }
        }
    }
    Some(font)
}

fn run_font(run: &Node, defaults: Option<&Node>) -> Font {
    let attr = |name: &str| run.attribute(name).or_else(|| defaults?.attribute(name));
    let child = |name: &str| {
        run.drawing_child(name)
            .or_else(|| defaults?.drawing_child(name))
    };
    let color = child("solidFill").and_then(super::area::plain_color);
    Font {
        size: attr("sz").and_then(|v| TextSize::new(v.parse().ok()?).ok()),
        bold: attr("b").map(|v| matches!(v, "1" | "true")),
        name: child("latin")
            .and_then(|n| n.attribute("typeface"))
            .map(str::to_owned),
        color,
    }
}

pub(super) fn read(spec: &mut Spec, chart: &Node, plot: &Node) {
    if let Some(title) = chart.child("title") {
        if title
            .child("tx")
            .and_then(|t| t.child("txData"))
            .and_then(|data| data.child("f"))
            .is_some()
        {
            spec.extended_settings_mut().linked_title = true;
        }
        if let Some(font) = font(title) {
            spec.extended_text_mut().title = font;
        }
    }
    for axis in plot.all("axis") {
        let Some(title) = axis.child("title") else {
            continue;
        };
        let tx = title.child("tx");
        let linked = tx
            .and_then(|n| n.child("txData"))
            .and_then(|n| n.child("f"))
            .is_some();
        let body = tx
            .and_then(|n| n.child("rich"))
            .or_else(|| title.child("txPr"));
        let mut runs = body
            .into_iter()
            .flat_map(|body| &body.children)
            .filter(|p| p.drawing && p.name == "p")
            .flat_map(|p| &p.children)
            .filter(|n| n.drawing && matches!(n.name.as_str(), "r" | "fld"));
        let first = runs.next();
        if linked && first.is_none() {
            spec.extended_settings_mut().linked_axis_without_run = true;
        }
        if linked || first.is_some_and(|n| n.name == "fld") || runs.next().is_some() {
            let value = usize::from(axis.child("valScaling").is_some());
            spec.extended_settings_mut().fixed_titles[value] = true;
        }
    }
    let mut axes = plot.all("axis");
    if let Some(first) = axes.next().and_then(font)
        && axes.all(|a| font(a).as_ref() == Some(&first))
    {
        spec.extended_text_mut().axis = first;
    }
    let pareto = spec.variant().kind == Kind::Pareto;
    if let Some(fmt) = plot
        .all("axis")
        .find(|a| a.child("valScaling").is_some() && !(pareto && a.child("units").is_some()))
        .and_then(|a| a.child("numFmt"))
        && let Some(code) = fmt.attribute("formatCode")
    {
        let settings = spec.extended_settings_mut();
        settings.text.number_format = Some(code.to_owned());
        settings.linked_number_format = matches!(fmt.attribute("sourceLinked"), Some("1" | "true"));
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
