//! A group's child coordinates and its placement on the slide.
use super::{ShapeEnum, shape_enum::GroupShape};
use crate::{Anchor, odraw::Flags};

/// The coordinate map through a sequence of nested OfficeArt groups.
#[derive(Clone, Copy, Debug)]
pub struct GroupTransform {
    center: [f64; 2],
    origin: [f64; 2],
    scale: [f64; 2],
    turn: i32,
    flips: Flags,
    oriented: bool,
}

impl GroupTransform {
    pub(crate) const IDENTITY: Self = Self {
        center: [0.; 2],
        origin: [0.; 2],
        scale: [1.; 2],
        turn: 0,
        flips: Flags::empty(),
        oriented: false,
    };

    /// Compose the groups at zero-based sibling indices, starting at the slide.
    #[must_use]
    pub fn enclosing(level: &[ShapeEnum<'static>], groups: &[usize]) -> Option<Self> {
        Self::walk(level, groups, None)
    }

    pub(crate) fn walk<'a>(
        mut level: &'a [ShapeEnum<'static>],
        groups: &[usize],
        mut path: Option<&mut Vec<&'a GroupShape<'static>>>,
    ) -> Option<Self> {
        let mut map = Self::IDENTITY;
        for &index in groups {
            let group = level.get(index)?.as_group()?;
            if let Some(ref mut path) = path {
                path.push(group);
            }
            map = map.enter(group)?;
            level = group.children();
        }
        Some(map)
    }

    pub(crate) fn enter(self, group: &GroupShape<'_>) -> Option<Self> {
        let b = group.child_bounds()?;
        let [l, t, r, d] = [b.left, b.top, b.right, b.bottom].map(f64::from);
        let (turn, flips) = group.orientation;
        let [x, y, w, h] = self.project(
            [group.left(), group.top(), group.width(), group.height()].map(f64::from),
            turn,
        );
        if r <= l || d <= t || w <= 0. || h <= 0. {
            return None;
        }
        // OfficeArt mirrors after the turn. Passing a parent rotation
        // through one child reflection reverses the rotation.
        let odd = flips.contains(Flags::FLIP_H) != flips.contains(Flags::FLIP_V);
        Some(Self {
            center: [x + w / 2., y + h / 2.],
            origin: [(l + r) / 2., (t + d) / 2.],
            scale: [w / (r - l), h / (d - t)],
            turn: (turn % (360 << 16) + if odd { -self.turn } else { self.turn }) % (360 << 16),
            flips: self.flips ^ flips,
            oriented: self.oriented || turn != 0 || !flips.is_empty(),
        })
    }

    fn orient(self, mut p: [f64; 2], inverse: bool) -> [f64; 2] {
        let mirror = |p: &mut [f64; 2]| {
            if self.flips.contains(Flags::FLIP_H) {
                p[0] = -p[0];
            }
            if self.flips.contains(Flags::FLIP_V) {
                p[1] = -p[1];
            }
        };
        if inverse {
            mirror(&mut p);
        }
        if self.turn != 0 {
            let (sin, cos) = (f64::from(self.turn) / 65536.).to_radians().sin_cos();
            let sin = if inverse { -sin } else { sin };
            p = [p[0] * cos - p[1] * sin, p[1] * cos + p[0] * sin];
        }
        if !inverse {
            mirror(&mut p);
        }
        p
    }

    // PowerPoint scales the stored rectangle before undoing its quadrant swap.
    fn scales(self, rotation: i32) -> [f64; 2] {
        if Anchor::is_transposed(rotation) {
            [self.scale[1], self.scale[0]]
        } else {
            self.scale
        }
    }

    /// Map a member's logical left, top, width and height into slide master units.
    /// The local clockwise rotation is in signed 16.16 degrees.
    #[must_use]
    pub fn project(self, b: [f64; 4], rotation: i32) -> [f64; 4] {
        let offset = self.orient(
            [0, 1].map(|i| (b[i] + b[i + 2] / 2. - self.origin[i]) * self.scale[i]),
            false,
        );
        let [sx, sy] = self.scales(rotation);
        let (w, h) = (b[2] * sx, b[3] * sy);
        [
            self.center[0] + offset[0] - w / 2.,
            self.center[1] + offset[1] - h / 2.,
            w,
            h,
        ]
    }

    pub(crate) fn local(self, b: [f64; 4], rotation: i32) -> [f64; 4] {
        let offset = self.orient([0, 1].map(|i| b[i] + b[i + 2] / 2. - self.center[i]), true);
        let [sx, sy] = self.scales(rotation);
        let (w, h) = (b[2] / sx, b[3] / sy);
        [
            self.origin[0] + offset[0] / self.scale[0] - w / 2.,
            self.origin[1] + offset[1] / self.scale[1] - h / 2.,
            w,
            h,
        ]
    }

    /// Whether positions depend on the orientations of enclosing groups.
    #[must_use]
    pub fn oriented(self) -> bool {
        self.oriented
    }
}
