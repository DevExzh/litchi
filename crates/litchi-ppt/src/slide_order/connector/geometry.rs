//! OfficeArt site indices and the directed diagonal of a connector frame.
use super::{ConnectionSite, Result, unsupported};
use crate::{
    Anchor,
    odraw::{self, Flags, Shape, prop::Id},
    record_wire as wire,
};
use std::f64::consts::FRAC_1_SQRT_2 as D;

type Point = [f64; 2];
static RECT: [Point; 4] = [[0., -1.], [-1., 0.], [0., 1.], [1., 0.]];
static ELLIPSE: [Point; 8] = [
    RECT[0],
    [-D, -D],
    RECT[1],
    [-D, D],
    RECT[2],
    [D, D],
    RECT[3],
    [D, -D],
];

#[derive(Clone, Copy)]
pub(super) struct Frame {
    pub(super) center: Point,
    size: Point,
    flags: Flags,
    angle: i32,
    kind: u16,
    basis: Option<[Point; 2]>,
}

impl Frame {
    pub(super) fn read(shape: &Shape<'_>) -> Result<Self> {
        let a = odraw::logical_anchor(shape)?.ok_or_else(unsupported)?;
        let size = [f64::from(a.width()), f64::from(a.height())];
        Ok(Self {
            center: [
                f64::from(a.left()) + size[0] / 2.,
                f64::from(a.top()) + size[1] / 2.,
            ],
            size,
            flags: shape.flags(),
            angle: shape.props().get_int(Id::Rotation).unwrap_or_default(),
            kind: shape.native_kind().raw(),
            basis: None,
        })
    }

    // Map a nested target through the child rectangle of every enclosing
    // group. Keep the two basis vectors separately for non-uniform scaling.
    pub(super) fn collect(
        shapes: &[Shape<'_>],
        frames: &mut std::collections::HashMap<u32, Option<Self>>,
        group: Option<(Self, odraw::Bounds)>,
    ) -> Result<()> {
        for shape in shapes {
            let slot = frames.get_mut(&shape.id());
            if slot.is_none() && shape.children().is_empty() {
                continue;
            }
            let Ok(mut frame) = Self::read(shape) else {
                continue;
            };
            if let Some((parent, bounds)) = group {
                let scale = [
                    f64::from(bounds.right) - f64::from(bounds.left),
                    f64::from(bounds.bottom) - f64::from(bounds.top),
                ];
                if scale.contains(&0.) {
                    continue;
                }
                let map = |p: Point| {
                    parent.point([
                        (p[0] - f64::from(bounds.left)) * 2. / scale[0] - 1.,
                        (p[1] - f64::from(bounds.top)) * 2. / scale[1] - 1.,
                    ])
                };
                let center = map(frame.center);
                frame.basis = Some([[1., 0.], [0., 1.]].map(|p| {
                    let q = map(frame.point(p));
                    [q[0] - center[0], q[1] - center[1]]
                }));
                frame.center = center;
            }
            if let Some(slot) = slot
                && slot.replace(frame).is_some()
            {
                return Err(unsupported());
            }
            if let Some(bounds) = shape.group_bounds() {
                Self::collect(shape.children(), frames, Some((frame, *bounds)))?;
            }
        }
        Ok(())
    }

    fn rotate(&self, [x, y]: Point, inverse: bool) -> Point {
        if self.angle == 0 {
            return [x, y];
        }
        let (s, c) = (f64::from(self.angle) / 65536.).to_radians().sin_cos();
        let s = if inverse { -s } else { s };
        [x * c - y * s, x * s + y * c]
    }

    fn point(&self, [mut x, mut y]: Point) -> Point {
        if let Some([u, v]) = self.basis {
            return [
                self.center[0] + x * u[0] + y * v[0],
                self.center[1] + x * u[1] + y * v[1],
            ];
        }
        if self.flags.contains(Flags::FLIP_H) {
            x = -x;
        }
        if self.flags.contains(Flags::FLIP_V) {
            y = -y;
        }
        let [u, v] = self.rotate([x * self.size[0] / 2., y * self.size[1] / 2.], false);
        [self.center[0] + u, self.center[1] + v]
    }

    pub(super) fn ends(&self) -> [Point; 2] {
        [self.point([-1., -1.]), self.point([1., 1.])]
    }

    pub(super) fn site(&self, site: ConnectionSite, other: Point) -> (u32, Option<Point>) {
        use ConnectionSite::*;
        let sites: &[Point] = match self.kind {
            3 | 23 | 120 => &ELLIPSE,
            5 => &[
                [0., -1.],
                [-0.5, 0.],
                [-1., 1.],
                [0., 1.],
                [1., 1.],
                [0.5, 0.],
            ],
            6 => &[
                [-1., -1.],
                [-1., 0.],
                [-1., 1.],
                [0., 1.],
                [1., 1.],
                [0., 0.],
            ],
            _ => &RECT,
        };
        let direction = match site {
            Fixed(i) => return (i, None),
            Carried(i) if i as usize >= sites.len() => return self.site(Auto, other),
            Carried(i) | Index(i) => return (i, sites.get(i as usize).map(|p| self.point(*p))),
            Center => return (0, Some(self.center)),
            Top => RECT[0],
            Left => RECT[1],
            Bottom => RECT[2],
            Right => RECT[3],
            Auto => {
                let dx = other[0] - self.center[0];
                let dy = other[1] - self.center[1];
                if dx.abs() >= dy.abs() {
                    [dx.signum(), 0.]
                } else {
                    [0., dy.signum()]
                }
            },
        };
        let normalized = Self {
            size: [2., 2.],
            center: [0., 0.],
            ..*self
        };
        let mut best = (f64::INFINITY, 0);
        for (i, &p) in sites.iter().enumerate() {
            let mut q = normalized.point(p);
            if self.basis.is_some() {
                let length = q[0].hypot(q[1]);
                if length > 0. {
                    q = [q[0] / length, q[1] / length];
                }
            }
            let distance = (q[0] - direction[0]).powi(2) + (q[1] - direction[1]).powi(2);
            if distance < best.0 {
                best = (distance, i);
            }
        }
        (best.1 as u32, Some(self.point(sites[best.1])))
    }

    pub(super) fn place(
        &self,
        shape: &[u8],
        [a, b]: [Point; 2],
        axes: [Option<i32>; 4],
        flips: [Option<bool>; 2],
    ) -> Result<Vec<u8>> {
        // Round the points independently on unrotated lines. Rounding the
        // extent first can displace a free end when the other site lies
        // halfway between two native units.
        let [a, b] = if self.angle == 0 {
            [a.map(f64::round), b.map(f64::round)]
        } else {
            [a, b]
        };
        let delta = self.rotate([b[0] - a[0], b[1] - a[1]], true);
        let mut rect = [0; 4];
        let mut flags = self.flags | Flags::CONNECTOR;
        for (i, flag) in [Flags::FLIP_H, Flags::FLIP_V].into_iter().enumerate() {
            let n = delta[i].abs().round();
            flags.set(
                flag,
                flips[i].unwrap_or(if n == 0. {
                    self.flags.contains(flag)
                } else {
                    delta[i] < 0.
                }),
            );
            let start = axes[i].map_or_else(|| ((a[i] + b[i] - n) / 2.).round(), f64::from);
            let end = start + axes[i + 2].map_or(n, f64::from);
            if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&start)
                || end > f64::from(i32::MAX)
            {
                return Err(unsupported());
            }
            rect[i] = start as i32;
            rect[i + 2] = end as i32;
        }
        let [l, t, r, b] = rect;
        let mut data = Vec::with_capacity(shape.len());
        for child in wire::children(shape)? {
            let child = child?;
            match wire::record_type(child)? {
                0xf00a if child.len() == 16 => {
                    data.extend_from_slice(&child[..12]);
                    data.extend_from_slice(&flags.bits().to_le_bytes());
                },
                0xf010 => {
                    let anchor =
                        if child.len() == 16 && rect.iter().all(|&n| i16::try_from(n).is_ok()) {
                            Anchor::small(l as i16, t as i16, r as i16, b as i16)?
                        } else {
                            Anchor::full(l, t, r, b)?
                        };
                    data.extend_from_slice(&anchor.for_rotation(0, self.angle)?.to_bytes());
                },
                _ => data.extend_from_slice(child),
            }
        }
        let mut result = wire::rebuild(shape, &data)?;
        wire::finish_drawing_edit(shape, &mut result, 0)?;
        Ok(result)
    }
}
