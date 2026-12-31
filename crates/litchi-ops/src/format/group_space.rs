//! Mapping a group member's box from its group's child coordinate space
//! into the coordinate space of the slide that holds the group.
//!
//! A drawing group declares two rectangles: its own box, in the coordinates
//! of its parent (the slide, or an enclosing group's child space), and a
//! child rectangle (`a:chOff`/`a:chExt`, ECMA-376 §20.1.7.5; the
//! `OfficeArtFSPGR` record, [MS-ODRAW] 2.2.38) that names the coordinates
//! its members' anchors are written in. The child rectangle maps linearly
//! onto the group's box, so a member's box on the slide is the composition
//! of that map for every enclosing group, innermost first.
//!
//! Group rotation and flips are not composed: the map takes the unrotated
//! group box, so a member of a rotated or flipped group reports the box it
//! would have if the group were not rotated or flipped.

use crate::PropValue;
use std::borrow::Cow;

/// The references of a `shapes` value.
pub(crate) fn references<'v>(value: &'v PropValue<'_>) -> Vec<Cow<'v, str>> {
    match value {
        PropValue::List(items) => items.iter().map(|item| item.to_string().into()).collect(),
        PropValue::Text(text) => {
            // A name in a predicate can hold a comma.
            let mut depth = 0_usize;
            text.split(|c: char| {
                match c {
                    '[' => depth += 1,
                    ']' => depth = depth.saturating_sub(1),
                    _ => {},
                }
                c == ',' && depth == 0
            })
            .map(|item| item.trim().into())
            .filter(|item: &Cow<'_, str>| !item.is_empty())
            .collect()
        },
        other => vec![other.to_string().into()],
    }
}

/// An axis-aligned affine map `p -> offset + scale * p`, per axis.
#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) struct GroupSpace {
    scale_x: f64,
    scale_y: f64,
    offset_x: f64,
    offset_y: f64,
}

impl GroupSpace {
    /// The map of a shape that is not inside a group.
    pub(crate) const IDENTITY: Self = Self {
        scale_x: 1.0,
        scale_y: 1.0,
        offset_x: 0.0,
        offset_y: 0.0,
    };

    /// The child-to-parent map of one group whose own box is `group`
    /// (`x, y, width, height`, in its parent's coordinates) and whose child
    /// rectangle is `child` (`x, y, width, height`, in the members'
    /// coordinates).
    ///
    /// A child rectangle with a zero (or negative) extent on an axis has no
    /// scale to map with; that axis falls back to an identity scale and only
    /// translates the child origin onto the group origin, so the members
    /// keep their authored sizes instead of a division by zero.
    pub(crate) fn of_group(group: [i64; 4], child: [i64; 4]) -> Self {
        // i64 to f64 is exact below 2^53, far beyond any drawing coordinate.
        let [gx, gy, gw, gh, cx, cy, cw, ch] = [
            group[0], group[1], group[2], group[3], child[0], child[1], child[2], child[3],
        ]
        .map(|value| value as f64);
        let scale = |group_extent: f64, child_extent: f64| {
            if child_extent > 0.0 {
                group_extent / child_extent
            } else {
                1.0
            }
        };
        let scale_x = scale(gw, cw);
        let scale_y = scale(gh, ch);
        Self {
            scale_x,
            scale_y,
            offset_x: gx - cx * scale_x,
            offset_y: gy - cy * scale_y,
        }
    }

    /// This map followed by `outer`: the map of a member of this group
    /// into the space `outer` maps into.
    pub(crate) fn then(self, outer: Self) -> Self {
        Self {
            scale_x: self.scale_x * outer.scale_x,
            scale_y: self.scale_y * outer.scale_y,
            offset_x: outer.offset_x + outer.scale_x * self.offset_x,
            offset_y: outer.offset_y + outer.scale_y * self.offset_y,
        }
    }

    /// Whether the map leaves every coordinate unchanged.
    pub(crate) fn is_identity(self) -> bool {
        self == Self::IDENTITY
    }

    /// The box `[x, y, width, height]` mapped into the outer space.
    pub(crate) fn map_box(self, [x, y, width, height]: [i64; 4]) -> [f64; 4] {
        let [x, y, width, height] = [x, y, width, height].map(|value| value as f64);
        [
            self.offset_x + self.scale_x * x,
            self.offset_y + self.scale_y * y,
            self.scale_x * width,
            self.scale_y * height,
        ]
    }

    /// The local value on `axis` (`0` x, `1` y, `2` width, `3` height)
    /// that maps to `value`, rounded to a whole unit; `None` when the axis
    /// scale is zero, so no local value maps there.
    #[cfg(feature = "pptx")]
    pub(crate) fn unmap(self, axis: usize, value: i64) -> Option<i64> {
        let (scale, offset) = match axis {
            0 => (self.scale_x, self.offset_x),
            1 => (self.scale_y, self.offset_y),
            2 => (self.scale_x, 0.0),
            _ => (self.scale_y, 0.0),
        };
        if scale == 0.0 || !scale.is_finite() {
            return None;
        }
        let local = (value as f64 - offset) / scale;
        local.is_finite().then(|| round(local))
    }

    /// The length of the segment from `(x1, y1)` to `(x2, y2)` once mapped
    /// into the outer space.
    #[cfg(feature = "ppt")]
    pub(crate) fn map_length(self, x1: i64, y1: i64, x2: i64, y2: i64) -> f64 {
        let (dx, dy) = ((x2 - x1) as f64, (y2 - y1) as f64);
        (dx * self.scale_x).hypot(dy * self.scale_y)
    }
}

/// A mapped coordinate rounded to the nearest whole unit, saturating at the
/// `i64` range.
pub(crate) fn round(value: f64) -> i64 {
    // The float-to-int `as` cast saturates, which is the intended clamp.
    value.round() as i64
}

#[cfg(test)]
mod tests {
    use super::GroupSpace;

    #[test]
    fn maps_a_scaled_child_space_onto_the_group_box() {
        // Group at (100, 200), 400 x 300, child space (0, 0) 800 x 600.
        let space = GroupSpace::of_group([100, 200, 400, 300], [0, 0, 800, 600]);
        assert_eq!(
            space.map_box([80, 60, 160, 120]),
            [140.0, 230.0, 80.0, 60.0]
        );
        #[cfg(feature = "ppt")]
        assert!((space.map_length(0, 0, 800, 0) - 400.0).abs() < 1e-9);
    }

    #[test]
    fn identity_child_space_leaves_member_boxes_unchanged() {
        let space = GroupSpace::of_group([10, 20, 30, 40], [10, 20, 30, 40]);
        assert!(space.is_identity());
        assert_eq!(space.map_box([11, 22, 5, 6]), [11.0, 22.0, 5.0, 6.0]);
    }

    #[test]
    fn zero_extent_child_space_falls_back_to_an_offset() {
        let space = GroupSpace::of_group([100, 100, 50, 50], [10, 20, 0, 0]);
        assert_eq!(space.map_box([15, 25, 7, 8]), [105.0, 105.0, 7.0, 8.0]);
    }

    #[test]
    fn nested_groups_compose_innermost_first() {
        let outer = GroupSpace::of_group([1000, 1000, 200, 200], [0, 0, 100, 100]);
        let inner = GroupSpace::of_group([10, 10, 50, 50], [0, 0, 500, 500]);
        let member = inner.then(outer);
        // (100, 100) in the inner space is (20, 20) in the outer child space,
        // which is (1040, 1040) on the slide; a 100-unit side scales by 0.1
        // and then by 2.
        assert_eq!(
            member.map_box([100, 100, 100, 100]),
            [1040.0, 1040.0, 20.0, 20.0]
        );
    }
}
