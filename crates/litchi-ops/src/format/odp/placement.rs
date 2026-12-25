//! Rotation, mirroring and position as the user sees them.
//!
//! `x` and `y` are the corner of the unturned box, which shares its centre
//! with the turned one, as in PowerPoint. ODF stores a turn about the page
//! origin and a move instead. Impress mirrors a custom shape after the turn,
//! so a single mirror reverses the stored angle. It mirrors pictures before
//! the turn and only from left to right: a vertical mirror is stored as a
//! horizontal one and half a turn. As this leaves two readings of a picture,
//! one of them is written with an angle beyond half a turn, which Impress
//! accepts and never writes itself.
use super::node::Node;
use crate::format::odf_units::odf_length;
use crate::value::Length;
use crate::{Code, Error, Result};
use litchi_odf_common::drawing::{
    GraphicAttribute as Attr,
    transform::{Motion, turn},
};
use litchi_odp::scene::{Attribute, Change, FrameContent, Object, ObjectKind, ObjectRef};
use std::f64::consts::{PI, TAU};

const NO_MIRROR: &str = "ODF mirrors only pictures and custom shapes with a geometry; use one of these or leave the flip out";

/// The keys after the graphic properties of shapes and pictures.
pub(super) static KEYS: [&str; 3] = ["rotation", "flipH", "flipV"];

/// The unturned box in EMU and its clockwise turn in degrees, as stored.
struct Stored {
    bounds: [f64; 4],
    angle: f64,
    /// Whether the other reading of a mirrored picture is meant.
    other: bool,
}

fn emu(raw: &str) -> Option<f64> {
    Length::parse(raw.trim()).ok().map(|l| l.emu() as f64)
}

/// Degrees from zero up to a full turn, at the precision PPTX has.
fn normalize(degrees: f64) -> f64 {
    ((degrees * 60_000.0).round() / 60_000.0).rem_euclid(360.0)
}

fn stored(object: &Object) -> Option<Stored> {
    let position = |raw: Option<&str>| raw.map_or(Some(0.0), emu);
    let [x, y] = [position(object.x())?, position(object.y())?];
    let [w, h] = [emu(object.width()?)?, emu(object.height()?)?];
    let Some(transform) = object.transform() else {
        return Some(Stored {
            bounds: [x, y, w, h],
            angle: 0.0,
            other: false,
        });
    };
    let motion = Motion::parse(transform, emu)?;
    let centre = turn([x + w / 2.0, y + h / 2.0], motion.clockwise);
    Some(Stored {
        bounds: [
            centre[0] + motion.offset[0] - w / 2.0,
            centre[1] + motion.offset[1] - h / 2.0,
            w,
            h,
        ],
        angle: normalize(motion.clockwise.to_degrees()),
        other: motion.clockwise.abs() > PI + 1e-9,
    })
}

/// Undo the rounding of a position that went through the turn: hundredths of
/// a point and of a millimetre stay what they were, and files of Impress hold
/// thousandths of a centimetre.
fn settle(value: f64) -> i64 {
    let nearest = |step: f64| (value / step).round() * step;
    [360.0, 127.0]
        .map(nearest)
        .into_iter()
        .find(|n| (n - value).abs() <= 2.0)
        .unwrap_or_else(|| nearest(360.0)) as i64
}

/// The corner of the unturned box, for an object that is turned.
pub(crate) fn turned_position(object: &Object) -> Option<[Length; 2]> {
    object.transform()?;
    let stored = stored(object).filter(|s| s.angle != 0.0)?;
    let [x, y, ..] = stored.bounds;
    Some([x, y].map(|v| Length::from_emu(settle(v))))
}

/// How an object is turned and mirrored.
#[derive(Clone, Copy, PartialEq)]
pub(super) struct View {
    pub(super) rotation: f64,
    pub(super) flip: [bool; 2],
}

fn view(object: &Object, mirror: Option<[bool; 2]>) -> Option<View> {
    let Stored { angle, other, .. } = stored(object)?;
    let flip = mirror.unwrap_or_default();
    Some(match object.kind() {
        ObjectKind::CustomShape if flip[0] != flip[1] => View {
            rotation: normalize(-angle),
            flip,
        },
        ObjectKind::Frame if mirror.is_some() && !flip[1] => picture_view(angle, flip[0], other),
        _ => View {
            rotation: angle,
            flip,
        },
    })
}

/// The mirrors a file states, or none when the object cannot be mirrored.
fn mirror(node: &Node<'_>, object: &Object) -> Result<Option<[bool; 2]>> {
    let file = node.file();
    let xml = file.content_xml()?;
    Ok(match (object.kind(), object.content()) {
        (ObjectKind::CustomShape, _) => node.scene().shape_mirror(xml, object),
        (ObjectKind::Frame, FrameContent::Image) => Some(picture_mirror(
            node.scene()
                .graphic_properties(xml, file.automatic_styles()?, object)
                .as_ref(),
        )),
        _ => None,
    })
}

fn picture_mirror(style: Option<&litchi_odp::scene::parts::GraphicProperties<'_>>) -> [bool; 2] {
    let raw = style.and_then(|s| s.get(Attr::Mirror)).unwrap_or_default();
    let has = |word| raw.split_ascii_whitespace().any(|w| w == word);
    [
        // The other horizontal values mirror odd or even pages of a text.
        has("horizontal"),
        has("vertical"),
    ]
}

/// One of [`KEYS`]; a mirror or turn that is not there has no value.
pub(crate) fn read(
    file: &super::Odp,
    object: &Object,
    style: Option<&litchi_odp::scene::parts::GraphicProperties<'_>>,
    index: usize,
) -> Option<crate::node::Value<'static>> {
    use crate::node::Value;
    // Most objects are neither turned nor mirrored.
    if index == 0 && object.transform().is_none() {
        return None;
    }
    let mirror = match object.kind() {
        ObjectKind::CustomShape => file
            .scene()
            .ok()?
            .shape_mirror(file.content_xml().ok()?, object),
        ObjectKind::Frame if object.content() == FrameContent::Image => Some(picture_mirror(style)),
        _ => None,
    };
    if index != 0
        && mirror.is_none_or(|m| m == [false; 2])
        && (object.transform().is_none() || object.kind() != ObjectKind::Frame)
    {
        return None;
    }
    let view = view(object, mirror)?;
    if index == 0 {
        (view.rotation != 0.0).then_some(Value::Number(view.rotation))
    } else {
        view.flip[index - 1].then_some(Value::Bool(true))
    }
}

/// The turn and mirrors one call asks for, with the caller's spellings.
#[derive(Debug, Default)]
pub(super) struct Request {
    rotation: Option<f64>,
    flip: [Option<bool>; 2],
    keys: [String; 3],
}

impl Request {
    pub(super) fn stage(&mut self, index: usize, key: &str, value: crate::value::Scalar<'_>) {
        use crate::value::Scalar;
        match (index, value) {
            (0, Scalar::Number(n)) => self.rotation = Some(normalize(n)),
            (i, Scalar::Bool(b)) if i > 0 => self.flip[i - 1] = Some(b),
            _ => unreachable!("placement value"),
        }
        key.clone_into(&mut self.keys[index]);
    }

    fn refuse(&self, index: usize, reason: &'static str) -> Error {
        Error::new(Code::UnsupportedProperty, reason)
            .with_format(litchi_core::FileFormat::Odp)
            .with_property_wire(self.keys[index].clone())
    }

    /// The transform of a new text box, whose box is known.
    pub(super) fn of_new(&self, geometry: &[String; 4]) -> Result<Option<String>> {
        if let Some(i) = self.flip.iter().position(|f| *f == Some(true)) {
            return Err(self.refuse(i + 1, NO_MIRROR));
        }
        let angle = self.rotation.unwrap_or_default();
        Ok((angle != 0.0).then(|| transform(sizes(geometry), angle, false)))
    }

    /// The transform of a new picture. A mirror joins its graphic properties.
    pub(super) fn of_new_picture(
        &self,
        geometry: &[String; 4],
        graphic: &mut Vec<(Attr, String)>,
    ) -> Option<String> {
        let (angle, mirrored, other) = picture(View {
            rotation: self.rotation.unwrap_or_default(),
            flip: self.flip.map(Option::unwrap_or_default),
        });
        if mirrored {
            graphic.push((Attr::Mirror, "horizontal".into()));
        }
        (angle != 0.0 || other).then(|| transform(sizes(geometry), angle, other))
    }
}

/// Read the stored angle and mirror of a picture. A mirrored picture upside
/// down is taken for one with a vertical mirror.
fn picture_view(angle: f64, mirrored: bool, other: bool) -> View {
    let vertical = other != (mirrored && (90.0..270.0).contains(&angle));
    View {
        rotation: normalize(angle - if vertical { 180.0 } else { 0.0 }),
        flip: [mirrored != vertical, vertical],
    }
}

/// How Impress stores the view of a picture: its angle and the only mirror,
/// and whether another view would be read from them.
fn picture(view: View) -> (f64, bool, bool) {
    let half = if view.flip[1] { 180.0 } else { 0.0 };
    let angle = normalize(view.rotation + half);
    let mirrored = view.flip[0] != view.flip[1];
    let other = picture_view(angle, mirrored, false) != view;
    (angle, mirrored, other)
}

fn sizes(geometry: &[String; 4]) -> [f64; 4] {
    std::array::from_fn(|i| emu(&geometry[i]).unwrap_or_default())
}

/// The transform that turns a box about its centre.
fn transform([x, y, w, h]: [f64; 4], degrees: f64, other: bool) -> String {
    let clockwise = degrees.to_radians();
    let corner = turn([w / 2.0, h / 2.0], clockwise);
    let [x, y] = [x + w / 2.0 - corner[0], y + h / 2.0 - corner[1]]
        .map(|v| odf_length(Length::from_emu(v.round() as i64)));
    // Impress reads the angle counterclockwise and in radians.
    let mut radians = -clockwise;
    if degrees > 180.0 {
        radians += TAU;
    }
    if other {
        radians += TAU.copysign(radians);
    }
    format!("rotate ({radians}) translate ({x} {y})")
}

/// Plan the placement of an existing object. Takes the geometry of the call
/// when a turned box needs it; leaves it when the box is upright.
pub(super) fn plan(
    node: &Node<'_>,
    reference: &ObjectRef,
    request: Option<&Request>,
    geometry: &mut [Option<String>; 4],
    graphic: &mut Vec<(Attr, String)>,
    changes: &mut Vec<Change>,
) -> Result<()> {
    if request.is_none() && geometry.iter().all(Option::is_none) {
        return Ok(());
    }
    let Some(object) = node.object() else {
        return Ok(());
    };
    if request.is_none() && object.transform().is_none() {
        return Ok(());
    }
    let mirrors = match request {
        Some(_) => mirror(node, object)?,
        None => None,
    };
    let blank = Request::default();
    let request = request.unwrap_or(&blank);
    for (i, flip) in request.flip.iter().enumerate() {
        if mirrors.is_none() && *flip == Some(true) {
            return Err(request.refuse(i + 1, NO_MIRROR));
        }
    }
    // The first requested change of this call, for a refusal.
    let first = [
        request.rotation.is_some(),
        request.flip[0].is_some() && mirrors.is_some(),
        request.flip[1].is_some() && mirrors.is_some(),
    ]
    .iter()
    .position(|asked| *asked);
    let (Some(stored), Some(old)) = (stored(object), view(object, mirrors)) else {
        return first.map_or(Ok(()), |i| {
            Err(request.refuse(
                i,
                if object
                    .transform()
                    .is_some_and(|raw| Motion::parse(raw, emu).is_none())
                {
                    "the object is skewed, scaled or placed by a matrix; undo that in Impress before turning or mirroring it"
                } else {
                    "the file states no width and height for the object; save it in Impress to add them"
                },
            ))
        });
    };
    let new = View {
        rotation: request.rotation.unwrap_or(old.rotation),
        flip: [0, 1].map(|i| request.flip[i].unwrap_or(old.flip[i])),
    };
    let mut set = |attribute, value| {
        changes.push(Change::SetAttribute {
            object: reference.clone(),
            attribute,
            value,
        });
    };
    let mut angle = stored.angle;
    let mut other = stored.other;
    if new != old {
        angle = new.rotation;
        if object.kind() == ObjectKind::CustomShape {
            if new.flip[0] != new.flip[1] {
                angle = normalize(-angle);
            }
            for (i, attribute) in [Attribute::MirrorHorizontal, Attribute::MirrorVertical]
                .into_iter()
                .enumerate()
            {
                if new.flip[i] != old.flip[i] {
                    set(attribute, Some(new.flip[i].to_string()));
                }
            }
        } else if let Some(current) = mirrors {
            let mirrored;
            (angle, mirrored, other) = picture(new);
            if current != [mirrored, false] {
                let file = node.file();
                if !node.scene().can_edit_graphic_style(
                    file.content_xml()?,
                    file.automatic_styles()?,
                    object,
                ) {
                    return Err(request.refuse(
                        first.unwrap_or_default(),
                        "the picture style has missing or alternate namespace prefixes",
                    ));
                }
                let value = if mirrored { "horizontal" } else { "none" };
                graphic.push((Attr::Mirror, value.to_owned()));
            }
        }
    }
    let turned = angle != 0.0 || other;
    if !turned && stored.angle == 0.0 && !stored.other {
        return Ok(());
    }
    let mut moved = (angle, other) != (stored.angle, stored.other);
    let mut target = stored.bounds;
    for (i, (new, old)) in geometry.iter_mut().zip(&mut target).enumerate() {
        if i < 2 {
            *old = settle(*old) as f64;
        }
        match new.as_deref().and_then(emu) {
            Some(value) if value != *old => {
                *old = value;
                moved = true;
            },
            _ => *new = None,
        }
    }
    if !moved {
        return Ok(());
    }
    set(
        Attribute::Transform,
        turned.then(|| transform(target, angle, other)),
    );
    for (new, value) in geometry.iter_mut().zip(target).take(2) {
        // The transform holds the position, or leaves it to the attributes.
        *new = (!turned).then(|| odf_length(Length::from_emu(value as i64)));
    }
    Ok(())
}
