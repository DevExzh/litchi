//! Connector endpoints and bounds in presentation coordinates.
use super::Odp;
use crate::{node::Value, value::Length};
use litchi_odf_common::drawing::GraphicAttribute;
use litchi_odp::scene::{Object, ObjectKind, Scene, parts::GraphicProperties};
use std::{borrow::Cow, cell::OnceCell};

pub(super) static PRESETS: crate::value::Tokens = crate::value::Tokens::new(
    "connector preset",
    &["straightConnector1", "bentConnector3", "curvedConnector3"],
    &[
        ("bentconnector2", 1),
        ("curve", 2),
        ("curved", 2),
        ("curvedconnector2", 2),
        ("elbow", 1),
        ("line", 0),
        ("straight", 0),
    ],
);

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

pub(super) fn route(scene: &Scene, xml: &str, object: &Object) -> Option<&'static str> {
    if object.kind() == ObjectKind::Line {
        return Some("line");
    }
    match scene.connector_attribute(xml, object, "type").as_deref() {
        Some("line") => Some("line"),
        Some("curve") => Some("curve"),
        Some("standard" | "lines") | None => Some("standard"),
        _ => None,
    }
}

#[inline(never)]
pub(crate) fn points(scene: &Scene, xml: &str, object: &Object) -> Option<[i64; 4]> {
    let coords = scene.connector_points(xml, object)?;
    let [x, y, u, v] = coords.map(|s| Length::parse(s.trim()).ok().map(Length::emu));
    Some([x?, y?, u?, v?])
}

#[inline(never)]
pub(crate) fn rectangle(object: &Object) -> Option<[i64; 4]> {
    if object.transform().is_some() {
        return None;
    }
    let [x, y, w, h] = [
        object.x().unwrap_or("0cm"),
        object.y().unwrap_or("0cm"),
        object.width()?,
        object.height()?,
    ]
    .map(|s| Length::parse(s).ok().map(Length::emu));
    let (x, y, w, h) = (x?, y?, w?, h?);
    Some([x, y, x.checked_add(w)?, y.checked_add(h)?])
}

#[inline(never)]
pub(crate) fn bounds([x, y, u, v]: [i64; 4]) -> Option<[i64; 4]> {
    Some([
        x.min(u),
        y.min(v),
        i64::try_from(x.abs_diff(u)).ok()?,
        i64::try_from(y.abs_diff(v)).ok()?,
    ])
}

#[derive(Default)]
pub(crate) struct Properties<'a> {
    xml: OnceCell<Option<&'a str>>,
    graphic: OnceCell<Option<GraphicProperties<'a>>>,
    bounds: OnceCell<Option<[i64; 4]>>,
}
impl<'a> Properties<'a> {
    pub(crate) fn get(
        &self,
        file: &'a Odp,
        object: &'a Object,
        key: &str,
    ) -> Option<Value<'static>> {
        let scene = file.scene().ok()?;
        let xml = (*self.xml.get_or_init(|| file.content_xml().ok()))?;
        let get = |name| scene.connector_attribute(xml, object, name);
        let end = usize::from(matches!(key, "to" | "toIdx" | "endShape" | "endIdx"));
        match key {
            "from" | "to" | "startShape" | "endShape" => {
                Some(Value::Text(Cow::Owned(get(IDS[end])?)))
            },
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
            "shape" => Some(Value::Text(Cow::Borrowed(
                match route(scene, xml, object)? {
                    "line" => "straight",
                    "curve" => "curve",
                    _ => "elbow",
                },
            ))),
            "color" | "lineWidth" => {
                let style = self.graphic.get_or_init(|| {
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
                    self.bounds
                        .get_or_init(|| bounds(points(scene, xml, object)?))
                        .as_ref()?[i],
                )))
            },
        }
    }
}

// Avoid indexing the common styles solely for warnings if the part does
// not even mention a dash or marker. The normal automatic styles index
// already supplies the direct stroke color and width.
#[derive(Default)]
pub(crate) struct Decorations<'a> {
    common: OnceCell<Option<&'a litchi_odp::scene::CommonStyles>>,
}

impl<'a> Decorations<'a> {
    pub(crate) fn get(&self, file: &'a Odp, xml: &str, object: &Object) -> [bool; 2] {
        let common = self.common.get_or_init(|| {
            let raw = file.styles_xml().ok()??;
            (raw.contains(":marker-") || raw.contains("dash"))
                .then(|| file.common_styles().ok())
                .flatten()
        });
        let Ok(styles) = file.automatic_styles() else {
            return [false; 2];
        };
        let Ok(scene) = file.scene() else {
            return [false; 2];
        };
        scene.connector_decorations(xml, object, styles, common.unwrap_or(&Default::default()))
    }
}
