//! A cell deletion applies the line map only within the selected columns
//! (up) or rows (left). A reference can straddle either edge of this band.

use super::{GridResult, Shift};
use litchi_sheet::{Rect, formula::CellRef};

impl Shift<'_> {
    /// Inclusive bounds perpendicular to the movement.
    pub(super) fn bounds(self) -> Option<(u32, u32)> {
        self.band.map(|rect| {
            if self.rows {
                (rect.start().column().get(), rect.end().1 - 1)
            } else {
                (rect.start().row().get(), rect.end().0 - 1)
            }
        })
    }

    pub(super) fn inside(self, r: u32, c: u32, s: u32, d: u32) -> bool {
        let (x, y) = if self.rows { (c, d) } else { (r, s) };
        self.bounds()
            .is_none_or(|(lo, hi)| lo <= x.min(y) && x.max(y) <= hi)
    }

    /// Merges, filters and formula groups cannot be divided into strips.
    pub(super) fn intact(self, rect: Rect, reason: &'static str) -> GridResult<bool> {
        if self.order().is_some() && self.translation(rect).is_none() {
            return Err(reason);
        }
        let Some((lo, hi)) = self.bounds() else {
            return Ok(true);
        };
        let (end, x, y) = if self.rows {
            (rect.end().0, rect.start().column().get(), rect.end().1)
        } else {
            (rect.end().1, rect.start().row().get(), rect.end().0)
        };
        if end <= self.at || y <= lo || x > hi {
            Ok(false)
        } else if x < lo || y > hi + 1 {
            Err(reason)
        } else {
            Ok(true)
        }
    }

    /// Excel leaves a straddling formula area alone unless the cut erases
    /// one entire side. In that case trim the perpendicular axis.
    pub(super) fn trim_side(self, a: &mut CellRef, b: &mut CellRef) {
        let Some((lo, hi)) = self.bounds() else {
            return;
        };
        let (first, last, x, y) = if self.rows {
            (a.row, b.row, &mut a.column, &mut b.column)
        } else {
            (a.column, b.column, &mut a.row, &mut b.row)
        };
        let erased = if self.live.is_empty() {
            first.min(last) >= self.at && first.max(last) < self.at + self.count
        } else {
            // A straddling area stays on its original line. Match the
            // requested position of a cut, not the record it removed.
            first == last && self.cuts.get(first as usize).is_some_and(|c| c.requested)
        };
        if erased {
            let (x, y) = if *x <= *y { (x, y) } else { (y, x) };
            if (lo..=hi).contains(x) {
                *x = hi + 1;
            } else if (lo..=hi).contains(y) {
                *y = lo - 1;
            }
        }
    }
}

impl Shift<'_> {
    /// A rule can cover disjoint ranges. Only its middle strip moves.
    pub(super) fn split(self, value: &str, rule: bool) -> GridResult<String> {
        use litchi_sheet::formula::text;
        let (lo, hi) = self.bounds().ok_or(super::INVALID)?;
        let mut out = String::new();
        for range in value.split_ascii_whitespace() {
            let (r, c, s, d) = text::parse_range(range).ok_or(super::INVALID)?;
            let (a, b, x, y) = if self.rows {
                (r, s, c, d)
            } else {
                (c, d, r, s)
            };
            let mut push = |x, y| {
                if !out.is_empty() {
                    out.push(' ');
                }
                out.push_str(&if self.rows {
                    text::range_text(a, x, b, y)
                } else {
                    text::range_text(x, a, y, b)
                });
            };
            // Excel keeps a rule across rows when a left shift cuts
            // through its right edge and some of its columns survive.
            let right_edge =
                rule && !self.rows && a < self.at && b < self.at + self.count && (x < lo || y > hi);
            if b < self.at || x > hi || y < lo || right_edge {
                push(x, y);
            } else {
                if x < lo {
                    push(x, lo - 1);
                }
                if y > hi {
                    push(hi + 1, y);
                }
                push(x.max(lo), y.min(hi));
            }
        }
        Ok(out)
    }
}
