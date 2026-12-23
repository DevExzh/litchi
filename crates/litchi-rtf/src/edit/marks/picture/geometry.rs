//! RTF goals and crop distances share an unscaled twip coordinate system.
//! Each axis scales the remaining (possibly extended) span independently.

mod intrinsic;

use super::{Error, Picture, PicturePatch};

const FULL: i32 = 100_000;
const CROP: Error = Error::unsupported_source(
    "RTF crop needs a positive picture size and must leave a visible span on both axes",
);

fn ratio(value: i32, multiplier: i32, divisor: i32) -> Option<i32> {
    if divisor <= 0 {
        return None;
    }
    let n = i64::from(value) * i64::from(multiplier);
    let d = i64::from(divisor);
    i32::try_from((n + n.signum() * (d / 2)) / d).ok()
}

#[derive(Clone, Copy)]
struct Axis {
    goal: Option<i32>,
    scale: i32,
    edges: [i32; 2],
}

impl Axis {
    fn visible(self) -> Option<i64> {
        let [a, b] = self.edges;
        Some(i64::from(self.goal?) - i64::from(a) - i64::from(b))
    }

    fn drawn(self) -> Option<i32> {
        i32::try_from(self.visible()?.checked_mul(i64::from(self.scale))? / 100).ok()
    }

    fn percentages(self) -> Option<[i32; 2]> {
        let [a, b] = self.edges;
        let percent = |v| {
            if v == 0 {
                Some(0)
            } else {
                ratio(v, FULL, self.goal?)
            }
        };
        Some([percent(a)?, percent(b)?])
    }

    fn at_goal(goal: i32, [a, b]: [i32; 2], scale: i32) -> Option<Self> {
        Some(Self {
            goal: Some(goal),
            scale,
            edges: [ratio(a, goal, FULL)?, ratio(b, goal, FULL)?],
        })
    }

    fn resolve(self, extent: Option<i32>, crop: [Option<i32>; 2]) -> Result<Option<Self>, Error> {
        let drawn = self.drawn();
        let resize = extent.is_some() && extent != drawn;
        if !resize && crop == [None, None] {
            return Ok(None);
        }
        if self.goal.is_none() && extent.is_none() {
            if self.edges == [0, 0] && crop.iter().all(|e| e.unwrap_or_default() == 0) {
                return Ok(None);
            }
            return Err(Error::unsupported_source(
                "the RTF picture has no known physical size. Set width and height together with the crop",
            ));
        }
        let [first, last] = self.percentages().ok_or(CROP)?;
        let [a, b] = crop;
        let fractions = [a.unwrap_or(first), b.unwrap_or(last)];
        // An aggregate crop may repeat zero edges on an axis with no
        // stored extent. That axis needs no size to leave it untouched.
        if !resize && fractions == [first, last] {
            return Ok(None);
        }
        let [a, b] = fractions;
        let remaining = i64::from(FULL) - i64::from(a) - i64::from(b);
        if remaining <= 0 {
            return Err(CROP);
        }
        let target = extent.or(drawn).filter(|v| *v > 0).ok_or(CROP)?;
        let scaled = i64::from(target) * 100;

        // Keep the goal if an integer percentage produces the exact extent.
        // At 100% some readers ignore the crop when computing the extent.
        if let Some(goal) = self.goal.filter(|n| *n > 0) {
            let mut candidate = Self::at_goal(goal, fractions, self.scale).ok_or(CROP)?;
            if !resize && candidate.edges == self.edges {
                return Ok(None);
            }
            if let Some(span) = candidate.visible().filter(|n| *n > 0) {
                let scale = (scaled + span - 1) / span;
                if let Ok(scale) = i32::try_from(scale) {
                    candidate.scale = scale;
                    if (scale != 100 || span == i64::from(goal))
                        && candidate.drawn() == Some(target)
                    {
                        return Ok(Some(candidate));
                    }
                }
            }
        }
        if fractions == [0, 0] {
            return Ok(Some(Self {
                goal: Some(target),
                scale: 100,
                edges: [0, 0],
            }));
        }

        // Recompute both edges against the final goal. Rounding each edge
        // can move their sum by a twip. Smaller scales give more unscaled
        // twips per displayed twip, including for large negative crops.
        for scale in [self.scale, 50, 25, 10, 1] {
            if scale <= 0 || scale == 100 {
                continue;
            }
            let s = i64::from(scale);
            let visible = (scaled + s - 1) / s;
            let ideal = (visible * i64::from(FULL) + remaining / 2) / remaining;
            for goal in [ideal, ideal + 1, ideal - 1, ideal + 2] {
                if let Ok(g) = i32::try_from(goal)
                    && g > 0
                    && let Some(candidate) = Self::at_goal(g, fractions, scale)
                    && candidate.drawn() == Some(target)
                {
                    return Ok(Some(candidate));
                }
            }
        }
        Err(CROP)
    }
}

impl Picture<'_> {
    fn axes(&self) -> [Axis; 2] {
        let [w, h] = if self.goal_width.is_some() && self.goal_height.is_some() {
            [None, None]
        } else {
            intrinsic::size(self)
        };
        [
            Axis {
                goal: self.goal_width.or(w),
                scale: self.scale_x.unwrap_or(100),
                edges: [self.crop.left.unwrap_or(0), self.crop.right.unwrap_or(0)],
            },
            Axis {
                goal: self.goal_height.or(h),
                scale: self.scale_y.unwrap_or(100),
                edges: [self.crop.top.unwrap_or(0), self.crop.bottom.unwrap_or(0)],
            },
        ]
    }

    /// Drawn width and height after cropping and scaling, in twips.
    #[must_use]
    pub fn display_twips(&self) -> [Option<i32>; 2] {
        self.axes().map(Axis::drawn)
    }

    /// Crop distances as fractions of the unscaled goal in thousandths of a percent.
    #[must_use]
    pub fn crop_percentages(&self) -> Option<[i32; 4]> {
        if self.crop == crate::PictureCrop::default() {
            return None;
        }
        let [x, y] = self.axes();
        let [l, r] = x.percentages()?;
        let [t, b] = y.percentages()?;
        Some([l, t, r, b])
    }
}

pub(super) type Controls = [Option<i32>; 8];

pub(super) fn fields(p: &Picture<'_>) -> Controls {
    [
        p.goal_width,
        p.goal_height,
        Some(p.scale_x.unwrap_or(100)),
        Some(p.scale_y.unwrap_or(100)),
        Some(p.crop.left.unwrap_or(0)),
        Some(p.crop.top.unwrap_or(0)),
        Some(p.crop.right.unwrap_or(0)),
        Some(p.crop.bottom.unwrap_or(0)),
    ]
}

pub(super) fn resolve(p: &Picture<'_>, patch: &PicturePatch) -> Result<Controls, Error> {
    let [x, y] = p.axes();
    let [l, t, r, b] = patch.crop;
    let [width, height] = patch.extent;
    let x = x.resolve(width, [l, r])?;
    let y = y.resolve(height, [t, b])?;
    Ok([
        x.and_then(|a| a.goal),
        y.and_then(|a| a.goal),
        x.map(|a| a.scale),
        y.map(|a| a.scale),
        x.map(|a| a.edges[0]),
        y.map(|a| a.edges[0]),
        x.map(|a| a.edges[1]),
        y.map(|a| a.edges[1]),
    ])
}
