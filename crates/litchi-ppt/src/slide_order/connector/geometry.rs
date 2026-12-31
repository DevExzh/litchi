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

/// The nearest box around the same centre that keeps whole units when its
/// width and height change places: both are even, or both are odd. No corner
/// moves by more than one unit.
pub(super) fn transposable(bounds: [Point; 2]) -> [Point; 2] {
    let mut best = (f64::INFINITY, bounds);
    for odd in [0., 1.] {
        let mut moved = 0.;
        let rounded = bounds.map(|[start, end]| {
            let (center, half) = ((start + end) / 2., (end - start) / 2.);
            let c = (center - odd / 2.).round() + odd / 2.;
            let h = (half - odd / 2.).round().max(0.) + odd / 2.;
            moved += (c - center).abs() + (h - half).abs();
            [c - h, c + h]
        });
        if moved < best.0 {
            best = (moved, rounded);
        }
    }
    best.1
}

#[derive(Clone, Copy)]
pub(super) struct Frame {
    pub(super) center: Point,
    size: Point,
    flags: Flags,
    angle: i32,
    kind: u16,
    /// The horizontal place of the top point of a triangle.
    apex: f64,
    basis: Option<[Point; 2]>,
}

impl Frame {
    pub(super) fn read(shape: &Shape<'_>) -> Result<Self> {
        let a = odraw::anchor(shape)?.ok_or_else(unsupported)?;
        let mut size = [f64::from(a.width()), f64::from(a.height())];
        let center = [
            f64::from(a.left()) + size[0] / 2.,
            f64::from(a.top()) + size[1] / 2.,
        ];
        let angle = shape.props().get_int(Id::Rotation).unwrap_or_default();
        // The stored box of a shape is transposed in the two vertical
        // sectors. The rounded box of another producer can have a centre
        // between two half units.
        if Anchor::is_transposed(angle) {
            size.swap(0, 1);
        }
        Ok(Self {
            center,
            size,
            flags: shape.flags(),
            angle,
            kind: shape.native_kind().raw(),
            apex: f64::from(shape.props().get_int(Id::AdjustValue).unwrap_or(10800)) / 10800. - 1.,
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

    // Called from many places: one copy of each keeps the program small.
    #[inline(never)]
    fn rotate(&self, [x, y]: Point, inverse: bool) -> Point {
        if self.angle == 0 {
            return [x, y];
        }
        let (s, c) = (f64::from(self.angle) / 65536.).to_radians().sin_cos();
        let s = if inverse { -s } else { s };
        [x * c - y * s, x * s + y * c]
    }

    #[inline(never)]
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

    /// Carry a member into slide coordinates as PowerPoint does when
    /// ungrouping. A single member reflection reverses the parent turn.
    /// The drawing writer will transpose the box from the old angle to
    /// the new one when it replaces the rotation property.
    pub(super) fn promote(
        &self,
        space: &odraw::Bounds,
        child: &Shape<'_>,
    ) -> Result<(Anchor, i32, Flags)> {
        let mut member = Self::read(child)?;
        if Anchor::is_transposed(member.angle) {
            member.size.swap(0, 1);
        }
        let origin = [space.left, space.top].map(f64::from);
        let extent = [
            f64::from(space.right) - origin[0],
            f64::from(space.bottom) - origin[1],
        ];
        if extent.iter().any(|n| *n <= 0.) {
            return Err(unsupported());
        }
        // PPT mirrors after rotating. Frame::point mirrors before
        // rotating, so reverse the turn for an odd number of mirrors.
        let mirrors = self.flags & (Flags::FLIP_H | Flags::FLIP_V);
        let odd = |flags: Flags| flags.contains(Flags::FLIP_H) != flags.contains(Flags::FLIP_V);
        let turn = self.angle % (360 << 16);
        let mut parent = *self;
        if odd(mirrors) {
            parent.angle = -turn;
        }
        let center =
            parent.point([0, 1].map(|i| (member.center[i] - origin[i]) * 2. / extent[i] - 1.));
        let angle = (member.angle % (360 << 16) + if odd(member.flags) { -turn } else { turn })
            % (360 << 16);
        // PowerPoint scales the stored box before applying the new turn.
        let size = [0, 1].map(|i| member.size[i] * self.size[i] / extent[i]);
        let mut bounds = [0, 1].map(|i| [center[i] - size[i] / 2., center[i] + size[i] / 2.]);
        if Anchor::is_transposed(member.angle) != Anchor::is_transposed(angle) {
            bounds = transposable(bounds);
        }
        if bounds
            .iter()
            .flatten()
            .any(|v| !(i32::MIN as f64..=i32::MAX as f64).contains(&v.round()))
        {
            return Err(unsupported());
        }
        let [[l, r], [t, b]] = bounds.map(|pair| pair.map(|v| v.round() as i32));
        Ok((Anchor::full(l, t, r, b)?, angle, mirrors))
    }

    pub(super) fn ends(&self) -> [Point; 2] {
        [self.point([-1., -1.]), self.point([1., 1.])]
    }

    pub(super) fn site(&self, site: ConnectionSite, other: Point) -> (u32, Option<Point>) {
        use ConnectionSite::*;
        let apex = self.apex.clamp(-1., 1.);
        let triangle = [
            [apex, -1.],
            [(apex - 1.) / 2., 0.],
            [-1., 1.],
            [apex, 1.],
            [1., 1.],
            [(apex + 1.) / 2., 0.],
        ];
        // The numbers that DrawingML gives the sites of the same presets.
        let sites: &[Point] = match self.kind {
            3 | 23 | 120 => &ELLIPSE,
            5 => &triangle,
            20 => &[[-1., -1.], [1., 1.]],
            86 => &[[-1., -1.], [-1., 1.], [1., 0.]],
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
            New(i) if i as usize >= sites.len() => return (i, self.site(Auto, other).1),
            Carried(i) | Index(i) | New(i) => {
                return (i, sites.get(i as usize).map(|p| self.point(*p)));
            },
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
            // The slanted side of a right triangle faces right, but its
            // middle is the centre of the frame.
            let p = if self.kind == 6 && i == 5 { RECT[3] } else { p };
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
        let delta = self.rotate([b[0] - a[0], b[1] - a[1]], true);
        let bounds = [0, 1].map(|i| {
            let size = delta[i].abs();
            let start = axes[i].map_or((a[i] + b[i] - size) / 2., f64::from);
            [start, start + axes[i + 2].map_or(size, f64::from)]
        });
        let bounds = if Anchor::is_transposed(self.angle) {
            transposable(bounds)
        } else {
            bounds.map(|edges| edges.map(f64::round))
        };
        let mut rect = [0; 4];
        let mut flags = self.flags | Flags::CONNECTOR;
        for (i, flag) in [Flags::FLIP_H, Flags::FLIP_V].into_iter().enumerate() {
            let [start, end] = bounds[i];
            flags.set(
                flag,
                flips[i].unwrap_or(if start == end || delta[i].abs() < 1e-6 {
                    self.flags.contains(flag)
                } else {
                    delta[i] < 0.
                }),
            );
            if start < f64::from(i32::MIN) || end > f64::from(i32::MAX) {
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
                    let anchor = anchor
                        .for_rotation(0, self.angle)
                        .map_err(|_| unsupported())?;
                    data.extend_from_slice(&anchor.to_bytes());
                },
                _ => data.extend_from_slice(child),
            }
        }
        let mut result = wire::rebuild(shape, &data)?;
        wire::finish_drawing_edit(shape, &mut result, 0)?;
        Ok(result)
    }
}
