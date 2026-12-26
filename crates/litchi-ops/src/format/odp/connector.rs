//! Connector endpoints and bounds in presentation coordinates.
use super::Odp;
use crate::{node::Value, value::Length};
use litchi_odf_common::drawing::GraphicAttribute;
use litchi_odp::scene::{
    AutomaticStyles, CommonStyles, Object, ObjectKind, Scene, parts::GraphicProperties,
};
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
    route_kind(
        object,
        scene.connector_attribute(xml, object, "type").as_deref(),
    )
    .map(|(odf, _)| odf)
}

#[inline(never)]
fn route_kind(object: &Object, kind: Option<&str>) -> Option<(&'static str, &'static str)> {
    if object.kind() == ObjectKind::Line || kind == Some("line") {
        return Some(("line", "straight"));
    }
    match kind {
        Some("curve") => Some(("curve", "curve")),
        Some("standard" | "lines") | None => Some(("standard", "elbow")),
        _ => None,
    }
}

pub(crate) fn preset(object: &Object, kind: Option<&str>) -> Option<Value<'static>> {
    route_kind(object, kind).map(|(_, name)| Value::Text(Cow::Borrowed(name)))
}

/// The four rectangular glue points in ODF order.
#[inline(never)]
pub(crate) fn glue_points([x, y, u, v]: [i64; 4]) -> [[i64; 2]; 4] {
    let (cx, cy) = (x.midpoint(u), y.midpoint(v));
    [[cx, y], [u, cy], [cx, v], [x, cy]]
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

pub(super) static SIDES: crate::value::Tokens = crate::value::Tokens::new(
    "connection side",
    &["top", "left", "bottom", "right", "center"],
    &[],
);

pub(crate) static PEN: &[(GraphicAttribute, crate::node::spec::PropSpec)] =
    super::graphic::OUTLINE.split_at(4).1;

// Indices after the common drawing properties in registry::CONNECTOR.
pub(crate) const SHAPE: usize = 4;
pub(crate) const COLOR: usize = 13;
pub(crate) const WIDTH: usize = 14;

#[derive(Default)]
pub(crate) struct Properties<'a> {
    xml: OnceCell<Option<&'a str>>,
    graphic: OnceCell<Option<GraphicProperties<'a>>>,
    bounds: OnceCell<Option<[i64; 4]>>,
}
impl<'a> Properties<'a> {
    // Offsets in the connector registry after the common drawing keys.
    // The original ID and site keys share the same wire values as their aliases.
    #[inline(never)]
    pub(crate) fn get(
        &self,
        file: &'a Odp,
        object: &'a Object,
        index: usize,
    ) -> Option<Value<'static>> {
        let scene = file.scene().ok()?;
        let xml = (*self.xml.get_or_init(|| file.content_xml().ok()))?;
        let get = |name| scene.connector_attribute(xml, object, name);
        match index {
            0 | 1 | 5 | 6 => Some(Value::Text(Cow::Owned(get(
                IDS[usize::from(matches!(index, 1 | 6))]
            )?))),
            2 | 3 | 7 | 8 => {
                let end = usize::from(matches!(index, 3 | 8));
                let site = get(SITES[end])?.parse().ok()?;
                Some(Value::Int(i64::from(reverse(site))))
            },
            SHAPE => preset(object, get("type").as_deref()),
            COLOR | WIDTH | 15..=18 => {
                let style = self.graphic.get_or_init(|| {
                    object.style_name()?;
                    scene.graphic_properties(xml, file.automatic_styles().ok()?, object)
                });
                let attr = match index {
                    COLOR => GraphicAttribute::Stroke,
                    WIDTH => GraphicAttribute::StrokeWidth,
                    _ => PEN[index - 15].0,
                };
                super::graphic::outline::read(file, style.as_ref()?, attr)
            },
            9..=12 => Some(Value::Length(Length::from_emu(
                self.bounds
                    .get_or_init(|| bounds(points(scene, xml, object)?))
                    .as_ref()?[index - 9],
            ))),
            _ => None,
        }
    }
}

// Avoid indexing the common styles solely for warnings if the part does
// not even mention a connector effect. The normal automatic styles index
// already supplies the direct stroke color and width.
#[derive(Default)]
pub(crate) struct Decorations<'a> {
    styles: OnceCell<Option<(&'a AutomaticStyles, Option<&'a CommonStyles>)>>,
    empty: CommonStyles,
}

impl<'a> Decorations<'a> {
    #[inline(never)]
    pub(crate) fn get(
        &self,
        file: &'a Odp,
        scene: &Scene,
        xml: &str,
        object: &Object,
    ) -> [bool; 4] {
        let styles = self.styles.get_or_init(|| {
            let common = file
                .styles_xml()
                .ok()
                .flatten()
                .filter(|raw| !file.is_flat() || raw.contains(":styles"))
                .filter(|raw| {
                    [":marker-", "dash", ":shadow", ":stroke-opacity"]
                        .iter()
                        .any(|s| raw.contains(s))
                })
                .and_then(|_| file.common_styles().ok());
            let automatic = file.automatic_styles().ok()?;
            (common.is_some() || automatic.has_connector_decorations())
                .then_some((automatic, common))
        });
        match *styles {
            Some((automatic, common)) => {
                scene.connector_decorations(xml, object, automatic, common.unwrap_or(&self.empty))
            },
            None => [false; 4],
        }
    }
}
