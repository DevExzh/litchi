//! OpenDocument Presentation adapters for the presentation authoring model.
mod audit;
mod chart;
mod footer;
mod geometry;
mod links;
mod read;
mod text;
mod timing;
mod write;

pub(super) use audit::SlideText;
pub(super) use read::read;
pub(super) use write::write;

use super::model::*;
use crate::shared::odf::read::Node;
use crate::shared::odf::{
    units::{emu_to_cm, parse_length},
    xml::push_attribute,
};
use litchi_odf_common::namespace::SVGNS;

fn attr(out: &mut String, name: &str, value: &str) {
    out.push(' ');
    out.push_str(name);
    out.push_str("=\"");
    push_attribute(out, value);
    out.push('"');
}

fn bounds(x: Xfrm) -> String {
    format!(
        r#" svg:x="{}" svg:y="{}" svg:width="{}" svg:height="{}""#,
        emu_to_cm(x.x),
        emu_to_cm(x.y),
        emu_to_cm(x.cx.max(0)),
        emu_to_cm(x.cy.max(0))
    )
}

fn length(v: Option<&str>) -> Option<i64> {
    parse_length(v?).and_then(|l| l.emu()).map(|r| r.value)
}

fn transform(n: Node<'_, '_>) -> Option<Xfrm> {
    let coord = |s| n.map_attribute((SVGNS, s), |v| length(Some(v)));
    if matches!(n.tag_name().name(), "circle" | "ellipse")
        && ["r", "rx", "ry", "cx", "cy"]
            .iter()
            .any(|k| n.attribute((SVGNS, *k)).is_some())
    {
        let (rx, ry) = if n.tag_name().name() == "circle" {
            let r = coord("r")?;
            (r, r)
        } else {
            (coord("rx")?, coord("ry")?)
        };
        if rx < 0 || ry < 0 {
            return None;
        }
        return Some(Xfrm {
            x: coord("cx")?.checked_sub(rx)?,
            y: coord("cy")?.checked_sub(ry)?,
            cx: rx.checked_mul(2)?,
            cy: ry.checked_mul(2)?,
            ..Default::default()
        });
    }
    let (x, y, w, h) = (coord("x"), coord("y"), coord("width"), coord("height"));
    if [x, y, w, h].iter().all(Option::is_none) {
        return None;
    }
    Some(Xfrm {
        x: x.unwrap_or(0),
        y: y.unwrap_or(0),
        cx: w.unwrap_or(0),
        cy: h.unwrap_or(0),
        ..Default::default()
    })
}

fn placeholder(kind: PlaceholderKind) -> &'static str {
    use PlaceholderKind::*;
    match kind {
        Title | CenterTitle | VerticalTitle => "title",
        SubTitle => "subtitle",
        Body | VerticalBody => "outline",
        Object | VerticalObject => "object",
        Chart => "chart",
        Table => "table",
        ClipArt | Picture => "graphic",
        Diagram => "orgchart",
        Media => "object",
        Date => "date-time",
        Footer => "footer",
        SlideNumber => "page-number",
        Header => "header",
        SlideImage => "page",
    }
}

fn placeholder_kind(s: &str) -> Option<PlaceholderKind> {
    use PlaceholderKind::*;
    Some(match s {
        "title" => Title,
        "subtitle" => SubTitle,
        "outline" | "notes" => Body,
        "object" => Object,
        "chart" => Chart,
        "table" => Table,
        "graphic" => Picture,
        "orgchart" => Diagram,
        "date-time" => Date,
        "footer" => Footer,
        "page-number" => SlideNumber,
        "header" => Header,
        "page" => SlideImage,
        _ => return None,
    })
}

#[cfg(test)]
mod tests;
