//! RTF goals and crop distances share an unscaled twip coordinate system.
//! Each axis scales the remaining (possibly extended) span independently.

mod intrinsic;

use super::{Error, Picture, PicturePatch};

const FULL: i32 = 100_000;
const CROP: &str = "the RTF crop needs a visible span and a representable picture scale";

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

    fn resolve(
        self,
        extent: Option<i32>,
        crop: [Option<i32>; 2],
    ) -> Result<Option<Self>, &'static str> {
        let drawn = self.drawn();
        let resize = extent.is_some() && extent != drawn;
        if !resize && crop == [None, None] {
            return Ok(None);
        }
        if self.goal.is_none() && extent.is_none() {
            if self.edges == [0, 0] && crop.iter().all(|e| e.unwrap_or_default() == 0) {
                return Ok(None);
            }
            return Err(
                "the RTF picture has no known physical size. Set width and height together with the crop",
            );
        }
        // An explicit extent can establish a missing reference even when
        // the source already has nonzero crop distances.
        let [first, last] = Self {
            goal: self.goal.or(extent),
            ..self
        }
        .percentages()
        .ok_or(CROP)?;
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
        let original = self.goal.filter(|n| *n > 0).unwrap_or(target);
        let candidate = Self::at_goal(original, fractions, self.scale).ok_or(CROP)?;
        if !resize && candidate.edges == self.edges {
            return Ok(None);
        }
        let span = candidate.visible().filter(|v| *v > 0).ok_or(CROP)?;
        let scaled = i64::from(target) * 100;
        let exact = (scaled + span - 1) / span;
        if exact <= i64::from(i16::MAX)
            && (exact != 100 || span == i64::from(original))
            && exact * span < scaled + 100
            && let Ok(scale) = i32::try_from(exact)
        {
            return Ok(Some(Self { scale, ..candidate }));
        }

        // For a fixed integer scale, the visible span must be in
        // [100 * target / scale, (100 * target + 99) / scale]. Each of
        // the two independently rounded crops can shift it by half a twip.
        // Search outwards from the ideal scale, stopping once the entire
        // interval is farther away than the closest exact goal so far.
        let base = i64::from(original);
        let full = i64::from(FULL);
        let ideal = scaled * full / remaining / base;
        let mut best = None;
        let mut distance = i64::MAX;
        for step in [-1, 1] {
            let mut scale = if step < 0 { ideal } else { ideal + 1 };
            // Bound the work even for extreme signed crops and sizes.
            for _ in 0..64 {
                if !(1..=i64::from(i16::MAX)).contains(&scale) {
                    break;
                }
                let s = scale;
                scale += step;
                // Some readers ignore the crop in the extent at 100%.
                if s == 100 && remaining != full {
                    continue;
                }
                let low = (scaled + s - 1) / s;
                let high = (scaled + 99) / s;
                if low > high {
                    continue;
                }
                let first = ((low - 1) * full / remaining).max(1);
                let last = ((high + 1) * full / remaining).min(i64::from(i32::MAX));
                if first > last {
                    continue;
                }
                let nearest = base.clamp(first, last);
                if (nearest - base).abs() >= distance {
                    break;
                }
                for delta in 0..=(last - first).min(32) {
                    for goal in [nearest - delta, nearest + delta] {
                        let diff = (goal - base).abs();
                        if diff >= distance || !(first..=last).contains(&goal) {
                            continue;
                        }
                        if let Some(axis) = Self::at_goal(goal as i32, fractions, s as i32)
                            && axis.drawn() == Some(target)
                        {
                            best = Some(axis);
                            distance = diff;
                        }
                    }
                    if (nearest - base).abs() + delta >= distance {
                        break;
                    }
                }
            }
        }
        if best.is_none() && fractions == [0, 0] {
            return Ok(Some(Self {
                goal: Some(target),
                scale: 100,
                edges: [0, 0],
            }));
        }
        best.map(Some).ok_or(CROP)
    }
}

impl crate::PictureCrop {
    /// Compute the RTF goal and edge distances in twips and the integer scale
    /// in percent. Fractions are in thousandths of one percent. Prefer the
    /// natural size as the goal so readers that interpret crops relative to
    /// the image header show the same region. Returns `None` if no scale fits.
    #[must_use]
    pub fn scaled_axis(span: i32, natural: Option<i32>, near: i32, far: i32) -> Option<[i32; 4]> {
        if span <= 0 {
            return None;
        }
        if near == 0 && far == 0 {
            return Some([span, 100, 0, 0]);
        }
        let mut rounded = None;
        for goal in [natural, Some(span)].into_iter().flatten() {
            let original = Axis {
                goal: Some(goal),
                scale: 100,
                edges: [0, 0],
            };
            if let Ok(Some(axis)) = original.resolve(Some(span), [Some(near), Some(far)]) {
                let found = [axis.goal?, axis.scale, axis.edges[0], axis.edges[1]];
                if (near == 0 || axis.edges[0] != 0) && (far == 0 || axis.edges[1] != 0) {
                    return Some(found);
                }
                // An edge below half a twip must not cost the other edge.
                rounded.get_or_insert(found);
            }
        }
        rounded
    }
}

impl Picture<'_> {
    fn axes(&self) -> [Axis; 2] {
        // Some producers spell a missing goal as zero on one or both axes.
        let width = self.goal_width.filter(|n| *n > 0);
        let height = self.goal_height.filter(|n| *n > 0);
        let [w, h] = if width.is_some() && height.is_some() {
            [None, None]
        } else {
            intrinsic::size(self)
        };
        [
            Axis {
                goal: width.or(w),
                scale: self.scale_x.unwrap_or(100),
                edges: [self.crop.left.unwrap_or(0), self.crop.right.unwrap_or(0)],
            },
            Axis {
                goal: height.or(h),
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

pub(super) fn resolve(
    p: &Picture<'_>,
    patch: &PicturePatch,
    replacing: bool,
) -> Result<Controls, Error> {
    let [x, y] = p.axes();
    let [l, t, r, b] = patch.crop;
    let [width, height] = patch.extent;
    // An implicit goal depends on the old image's density. Materialize it
    // before replacing the image, including when an equal size was supplied.
    let (old_w, old_h) = if replacing {
        (x.goal, y.goal)
    } else {
        (None, None)
    };
    let x = x
        .resolve(width, [l, r])
        .map_err(|reason| Error::PictureCrop {
            vertical: false,
            reason,
        })?;
    let y = y
        .resolve(height, [t, b])
        .map_err(|reason| Error::PictureCrop {
            vertical: true,
            reason,
        })?;
    Ok([
        x.and_then(|a| a.goal).or(old_w),
        y.and_then(|a| a.goal).or(old_h),
        x.map(|a| a.scale),
        y.map(|a| a.scale),
        x.map(|a| a.edges[0]),
        y.map(|a| a.edges[0]),
        x.map(|a| a.edges[1]),
        y.map(|a| a.edges[1]),
    ])
}
