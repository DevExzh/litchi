//! Keynote frame properties and their units.

use super::{Code, Geometry, Node, PropValue, Result, Scalar, ValueType, refusal};
use crate::value::LengthSpec;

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
    if !points.is_finite() || (extent && points <= 0.0) {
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
        {
            geometry = geometry.with_rotation(*rotation as f32);
        }
    }
    Some(geometry)
}
