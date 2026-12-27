//! A position map is built once per edit, before projecting any effect.
//! Copied spans translate by a fixed offset. Touching a replacement
//! includes its whole new span. Deleted units have no entry.
use std::ops::Range;

#[derive(Default)]
pub(super) struct Positions(Vec<Span>);

struct Span {
    old: Range<usize>,
    new: Range<usize>,
    replaced: bool,
}

impl Positions {
    fn copy(&mut self, old: Range<usize>, start: usize) {
        if !old.is_empty() {
            self.0.push(Span {
                new: start..start + old.len(),
                old,
                replaced: false,
            });
        }
    }

    /// The matcher reports the old interval and the cumulative new end.
    /// It never matches or inserts a paragraph mark.
    pub(super) fn exact(old: &[u16], new: &[u16], edits: &[(usize, usize, usize)]) -> Option<Self> {
        let mut map = Self::default();
        let (mut from, mut to) = (0usize, 0usize);
        for &(a, b, end) in edits {
            let gap = old.get(from..a)?;
            let start = to.checked_add(gap.len())?;
            if gap != new.get(to..start)?
                || a >= b
                || old.get(a..b)?.contains(&super::MARK)
                || new.get(start..end)?.contains(&super::MARK)
            {
                return None;
            }
            map.copy(from..a, to);
            if start < end {
                map.0.push(Span {
                    old: a..b,
                    new: start..end,
                    replaced: true,
                });
            }
            (from, to) = (b, end);
        }
        if old.get(from..)? != new.get(to..)? {
            return None;
        }
        // PowerPoint counts the final implicit mark.
        map.copy(from..old.len() + 1, to);
        Some(map)
    }

    /// The first and last surviving positions of one half-open effect.
    pub(super) fn project(&self, a: usize, b: usize) -> Option<(usize, usize)> {
        let first = self.0.partition_point(|span| span.old.end <= a);
        let end = self.0.partition_point(|span| span.old.start < b);
        let spans = self.0.get(first..end)?;
        let (left, right) = (spans.first()?, spans.last()?);
        let mut start = left.new.start;
        let mut stop = right.new.end;
        if !left.replaced {
            start += a.saturating_sub(left.old.start);
        }
        if !right.replaced {
            stop -= right.old.end.saturating_sub(b);
        }
        (start < stop).then_some((start, stop))
    }
}
