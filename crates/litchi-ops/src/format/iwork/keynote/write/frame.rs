//! Keynote frame properties and their units.

use super::{Code, Geometry, Node, PropValue, Result, Scalar, ValueType, refusal};
use crate::value::LengthSpec;
use litchi_keynote::slide::drawable::{Error, Refusal, Unsupported};

/// The value of a length key in points; `null` is refused.
pub(super) fn points(value: &PropValue<'_>, key: &'static str, extent: bool) -> Result<f32> {
    let ty = ValueType::Length(if extent {
        LengthSpec::EXTENT
    } else {
        LengthSpec::POSITION
    });
    let points = value
        .with_coerced(ty, |scalar| {
            Ok(scalar.and_then(|scalar| match scalar {
                Scalar::Length(length) => Some(length.points()),
                _ => None,
            }))
        })
        .map_err(|error| error.with_property_wire(key))?
        .ok_or_else(|| {
            refusal(Code::InvalidValue, "a frame property cannot be cleared")
                .with_property_wire(key.to_owned())
        })?;
    let points = points as f32;
    if !points.is_finite()
        || (extent && points <= 0.0)
        || (matches!(key, "width" | "height") && points < 0.0)
    {
        return Err(refusal(
            Code::InvalidValue,
            "a frame needs finite coordinates and a positive size",
        )
        .with_property_wire(key.to_owned()));
    }
    Ok(points)
}

/// The value of `rotation` in degrees; `null` is refused.
pub(super) fn degrees(value: &PropValue<'_>) -> Result<f32> {
    let degrees = value
        .with_coerced(ValueType::Number, |scalar| {
            Ok(scalar.and_then(|scalar| match scalar {
                Scalar::Number(value) => Some(value),
                Scalar::Int(value) => Some(value as f64),
                _ => None,
            }))
        })
        .map_err(|error| error.with_property_wire("rotation"))?
        .ok_or_else(|| {
            refusal(Code::InvalidValue, "a frame property cannot be cleared")
                .with_property_wire("rotation".to_owned())
        })?;
    let degrees = degrees as f32;
    if !degrees.is_finite() {
        return Err(refusal(Code::InvalidValue, "the rotation must be finite")
            .with_property_wire("rotation".to_owned()));
    }
    Ok(degrees)
}

/// The frame of an item: its `x`, `y`, `width`, `height` and `rotation`.
pub(super) fn frame_of(node: &Node<'_>) -> Option<Geometry> {
    let item = node.item();
    let length = |key| match item.value(key) {
        Some(crate::node::Value::Length(length)) => Some(length.points() as f32),
        _ => None,
    };
    let mut geometry = Geometry::new(
        length("x")?,
        length("y")?,
        length("width")?,
        length("height")?,
    );
    if let Some(crate::node::Value::Number(rotation)) = item.value("rotation") {
        geometry = geometry.with_rotation(*rotation as f32);
    }
    Some(geometry)
}

fn canonical(key: &str) -> Option<&'static str> {
    ["x", "y", "width", "height", "rotation"]
        .into_iter()
        .find(|name| name.eq_ignore_ascii_case(key))
}

pub(in crate::format::iwork::keynote) fn supported(kind: &str, key: &str) -> bool {
    canonical(key).is_some()
        && matches!(
            kind,
            "placeholder"
                | "shape"
                | "picture"
                | "connector"
                | "video"
                | "audio"
                | "table"
                | "chart"
                | "group"
        )
}

pub(super) fn updated(mut frame: Geometry, key: &str, value: &PropValue<'_>) -> Result<Geometry> {
    match canonical(key).unwrap_or_default() {
        "x" => frame.x = points(value, "x", false)?,
        "y" => frame.y = points(value, "y", false)?,
        "width" => frame.width = points(value, "width", frame.width != 0.0)?,
        "height" => frame.height = points(value, "height", frame.height != 0.0)?,
        _ => frame.rotation = Some(degrees(value)?),
    }
    Ok(frame)
}

pub(super) fn same(a: Geometry, b: Geometry) -> bool {
    use super::super::emu;
    a.rotation == b.rotation
        && emu(a.x) == emu(b.x)
        && emu(a.y) == emu(b.y)
        && emu(a.width) == emu(b.width)
        && emu(a.height) == emu(b.height)
}

/// The slide and the position in it of the object behind `node`.
fn owner(node: &Node<'_>) -> (usize, usize) {
    let [slide, _, _, drawable] = node.item().leaf();
    (slide as usize, drawable as usize)
}

impl super::Pending {
    /// The staged frame of `node`, with the item that staged it.
    pub(in crate::format::iwork::keynote) fn frame(
        &self,
        node: &Node<'_>,
    ) -> Option<(Geometry, usize)> {
        self.frames.get(&owner(node)).copied()
    }

    /// Put back what [`Self::frame`] returned.
    pub(in crate::format::iwork::keynote) fn restore_frame(
        &mut self,
        node: &Node<'_>,
        frame: Option<(Geometry, usize)>,
    ) {
        match frame {
            Some(frame) => self.frames.insert(owner(node), frame),
            None => self.frames.remove(&owner(node)),
        };
    }

    pub(super) fn stage_frame(
        &mut self,
        file: &super::Iwork,
        node: &Node<'_>,
        key: &str,
        value: &PropValue<'_>,
        index: usize,
    ) -> Result<bool> {
        let item = node.item();
        let (slide, drawable) = owner(node);
        let unsupported = |message| {
            refusal(Code::UnsupportedProperty, message).with_property_wire(key.to_owned())
        };
        let legacy = matches!(item.type_name(), "placeholder" | "shape" | "picture");
        let (original, locked) = if legacy {
            if drawable == super::NONE {
                return Err(refusal(
                    Code::UnsupportedCapability,
                    "this placeholder has no frame on its slide",
                )
                .with_property_wire(key.to_owned()));
            }
            (
                frame_of(node).ok_or_else(|| {
                    refusal(Code::UnsupportedCapability, "the drawable records no frame")
                        .with_property_wire(key.to_owned())
                })?,
                false,
            )
        } else {
            // Public lengths round to EMUs. Keep the exact binary32 values
            // for every component the caller leaves alone.
            // The resolved slide index is bounded by the presentation's
            // slide list. Populate only the slides reached by this run.
            if self.originals.len() <= slide {
                self.originals.resize_with(slide + 1, || None);
            }
            let list = &mut self.originals[slide];
            if list.is_none() {
                let package = file
                    .keynote()
                    .ok_or_else(|| refusal(Code::InternalError, "missing Keynote package"))?;
                *list = Some(
                    package
                        .slide_drawable_list(super::SlideSelector::index(slide))
                        .map_err(|e| super::failure(super::LeafError::KeynoteDrawables(e)))?,
                );
            }
            let object = list
                .as_deref()
                .unwrap_or_default()
                .get(drawable)
                .ok_or_else(|| refusal(Code::PathNotFound, "missing slide object"))?;
            let frame = object
                .geometry()
                .ok_or_else(|| unsupported("this object has no frame to change in Keynote"))?;
            (frame, object.is_locked())
        };
        let current = self
            .frames
            .get(&(slide, drawable))
            .map_or(original, |(frame, _)| *frame);
        let next = updated(current, key, value).map_err(|error| error.with_property_wire(key))?;
        if next == current || (!legacy && same(next, current)) {
            return Ok(false);
        }
        if locked {
            return Err(unsupported(
                "unlock the object in Keynote before changing its frame",
            ));
        }
        if item.type_name() == "audio" && !matches!(canonical(key), Some("x" | "y")) {
            return Err(unsupported(
                "audio controls have no visible frame to resize or rotate, use x or y to move them",
            ));
        }
        if item.type_name() == "connector" && original.height == 0.0 && next.height != 0.0 {
            return Err(unsupported(
                "a straight line has no height, set width for its length and rotation for its direction",
            ));
        }
        // Refuse a group's size here, so that the warning policy can skip
        // it and keep the other properties of the command.
        if item.type_name() == "group"
            && (next.width, next.height) != (current.width, current.height)
            && let Some(package) = file.keynote()
            && let Err(error) = package.edit_slide_drawables().set_geometry(
                super::SlideSelector::index(slide),
                super::DrawableSelector::index(drawable),
                next,
            )
        {
            return Err(self
                .frame_error(error, slide, drawable, next)
                .with_property_wire(key.to_owned()));
        }
        self.frames.insert((slide, drawable), (next, index));
        Ok(true)
    }

    pub(super) fn frame_error(
        &self,
        error: Error,
        slide: usize,
        drawable: usize,
        target: Geometry,
    ) -> crate::Error {
        let Error::Refused(Refusal::Unsupported { reason }) = error else {
            return super::failure(super::LeafError::KeynoteDrawables(error));
        };
        let Some(before) = self
            .originals
            .get(slide)
            .and_then(Option::as_ref)
            .and_then(|list| list.get(drawable))
            .and_then(|d| d.geometry())
        else {
            return super::failure(super::LeafError::KeynoteDrawables(error));
        };
        let extent = if before.width != target.width {
            "width"
        } else {
            "height"
        };
        let (message, key) = match reason {
            Unsupported::TableStorage => (
                "this table shares its grid with another object, separate the tables in Keynote before resizing",
                extent,
            ),
            Unsupported::GroupSize => (
                "the objects in the group keep their own sizes, resize the group in Keynote",
                extent,
            ),
            Unsupported::Kind {
                kind: litchi_keynote::slide::drawable::Kind::Line,
            } => (
                "move the objects at the ends of the connection line in Keynote",
                if before.x != target.x {
                    "x"
                } else if before.y != target.y {
                    "y"
                } else if before.width != target.width {
                    "width"
                } else if before.height != target.height {
                    "height"
                } else {
                    "rotation"
                },
            ),
            _ => return super::failure(super::LeafError::KeynoteDrawables(error)),
        };
        refusal(Code::UnsupportedProperty, message).with_property_wire(key)
    }
}
