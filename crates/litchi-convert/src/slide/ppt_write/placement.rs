//! Flatten groups with audio into the slide coordinate system.

use super::{Location, Result, Shape, ShapeKind, Space, Writer, Xfrm};
use crate::slide::model::{MediaKind, Opaque};

pub(super) fn has_media(
    shapes: &[Shape],
    sounds: &super::sounds::Sounds<'_>,
    slide: usize,
) -> bool {
    shapes.iter().any(|shape| {
        sounds.has_action(slide, shape.id)
            || match &shape.kind {
                ShapeKind::Opaque {
                    what: Opaque::Media,
                    payload: Some(payload),
                    ..
                } => payload.media_kind == Some(MediaKind::Audio),
                ShapeKind::Group { children, .. } => has_media(children, sounds, slide),
                _ => false,
            }
    })
}

#[derive(Clone, Copy)]
pub(super) struct Transform {
    x: [f64; 3],
    y: [f64; 3],
}

impl Transform {
    pub(super) fn group(g: Xfrm, child: (i64, i64, i64, i64)) -> Self {
        let (sin, cos) = (f64::from(g.rotation) / 60_000.).to_radians().sin_cos();
        let sx = g.cx as f64 / child.2.max(1) as f64 * if g.flip_h { -1. } else { 1. };
        let sy = g.cy as f64 / child.3.max(1) as f64 * if g.flip_v { -1. } else { 1. };
        let axis = |a: f64, b: f64, center: f64| {
            [
                a,
                b,
                center
                    - a * (child.0 as f64 + child.2 as f64 / 2.)
                    - b * (child.1 as f64 + child.3 as f64 / 2.),
            ]
        };
        Self {
            x: axis(cos * sx, -sin * sy, g.x as f64 + g.cx as f64 / 2.),
            y: axis(sin * sx, cos * sy, g.y as f64 + g.cy as f64 / 2.),
        }
    }

    fn compose(self, inner: Self) -> Self {
        let axis = |[a, b, c]: [f64; 3]| {
            [
                a * inner.x[0] + b * inner.y[0],
                a * inner.x[1] + b * inner.y[1],
                a * inner.x[2] + b * inner.y[2] + c,
            ]
        };
        Self {
            x: axis(self.x),
            y: axis(self.y),
        }
    }

    fn bounds(self, r: Xfrm) -> Xfrm {
        let axis = |[a, b, c]: [f64; 3]| {
            let x = a * r.cx as f64;
            let y = b * r.cy as f64;
            let origin = a * r.x as f64 + b * r.y as f64 + c + x.min(0.) + y.min(0.);
            (origin.round() as i64, (x.abs() + y.abs()).round() as i64)
        };
        let (x, cx) = axis(self.x);
        let (y, cy) = axis(self.y);
        Xfrm { x, y, cx, cy, ..r }
    }
}

impl Writer<'_, '_, '_> {
    pub(super) fn flatten_media(
        &mut self,
        slide: usize,
        children: &[Shape],
        transform: Transform,
        location: Location,
    ) -> Result<()> {
        for shape in children {
            let location = match location {
                Location::Shape { container, .. } => self.drawing_location(container),
                other => other,
            };
            let before = self
                .builder
                .slide_shape_count(slide)
                .map_err(super::write_error)?;
            if let ShapeKind::Group { child, children } = &shape.kind {
                self.frame_losses(shape, location, true)?;
                let next = shape.xfrm.map_or(transform, |g| {
                    transform.compose(Transform::group(g, *child))
                });
                self.flatten_media(slide, children, next, location)?;
            } else {
                let mut placed = shape.clone();
                placed.xfrm = shape.xfrm.map(|r| transform.bounds(r));
                self.shape(slide, &placed, Space::IDENTITY, location)?;
            }
            let after = self
                .builder
                .slide_shape_count(slide)
                .map_err(super::write_error)?;
            self.sounds.actions(
                slide,
                shape.id,
                (after == before + 1 && !matches!(shape.kind, ShapeKind::Group { .. }))
                    .then_some(before),
                location,
                self.recorder,
            )?;
        }
        Ok(())
    }
}
