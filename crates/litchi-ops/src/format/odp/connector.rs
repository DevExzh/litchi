//! Connector endpoints and bounds in presentation coordinates.
use super::Odp;
use crate::{node::Value, value::Length};
use litchi_odf_common::drawing::GraphicAttribute;
use litchi_odp::scene::{Object, ObjectKind, parts::GraphicProperties};
use std::{borrow::Cow, cell::OnceCell};

pub(crate) const IDS: [&str; 2] = ["start-shape", "end-shape"];
pub(crate) const SITES: [&str; 2] = ["start-glue-point", "end-glue-point"];

// ODF 1.3 Part 3 §19.187 counts clockwise, DrawingML counts left first.
pub(crate) fn reverse(site: u32) -> u32 {
    match site {
        1 => 3,
        3 => 1,
        n => n,
    }
}

pub(crate) fn route(file: &Odp, object: &Object) -> Option<&'static str> {
    if object.kind() == ObjectKind::Line {
        return Some("line");
    }
    match file
        .scene()
        .ok()?
        .connector_attribute(file.content_xml().ok()?, object, "type")
        .as_deref()
    {
        Some("line") => Some("line"),
        Some("curve") => Some("curve"),
        Some("standard" | "lines") | None => Some("standard"),
        _ => None,
    }
}

pub(crate) fn points(file: &Odp, object: &Object) -> Option<[i64; 4]> {
    let coords = file
        .scene()
        .ok()?
        .connector_points(file.content_xml().ok()?, object)?;
    let [x, y, u, v] = coords.map(|s| Length::parse(s.trim()).ok().map(Length::emu));
    Some([x?, y?, u?, v?])
}

pub(crate) fn bounds([x, y, u, v]: [i64; 4]) -> Option<[i64; 4]> {
    Some([
        x.min(u),
        y.min(v),
        i64::try_from(x.abs_diff(u)).ok()?,
        i64::try_from(y.abs_diff(v)).ok()?,
    ])
}

pub(crate) fn read<'a>(
    file: &'a Odp,
    object: &'a Object,
    graphic: &OnceCell<Option<GraphicProperties<'a>>>,
    key: &str,
) -> Option<Value<'static>> {
    let scene = file.scene().ok()?;
    let xml = file.content_xml().ok()?;
    let get = |name| scene.connector_attribute(xml, object, name);
    let end = usize::from(matches!(key, "to" | "toIdx" | "endShape" | "endIdx"));
    match key {
        "from" | "to" | "startShape" | "endShape" => Some(Value::Text(Cow::Owned(get(IDS[end])?))),
        "fromIdx" | "toIdx" | "startIdx" | "endIdx" => {
            let site = match get(SITES[end]) {
                Some(n) => n.parse().ok()?,
                None => {
                    get(IDS[end])?;
                    0
                },
            };
            Some(Value::Int(i64::from(reverse(site))))
        },
        "shape" => Some(Value::Text(Cow::Borrowed(match route(file, object)? {
            "line" => "straight",
            "curve" => "curve",
            _ => "elbow",
        }))),
        "color" | "lineWidth" => {
            let style = graphic.get_or_init(|| {
                object.style_name()?;
                scene.graphic_properties(xml, file.automatic_styles().ok()?, object)
            });
            super::graphic::read(
                style.as_ref()?,
                if key == "color" {
                    GraphicAttribute::Stroke
                } else {
                    GraphicAttribute::StrokeWidth
                },
            )
        },
        _ => {
            let i = ["x", "y", "width", "height"]
                .iter()
                .position(|k| *k == key)?;
            Some(Value::Length(Length::from_emu(
                bounds(points(file, object)?)?[i],
            )))
        },
    }
}
