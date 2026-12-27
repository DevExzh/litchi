//! A position map is built once per edit, before projecting any effect.
//! Each span records the positions of surviving characters. An edit
//! can change the distance between them without creating new endpoints.
use super::{Matches, Part};
use std::ops::Range;

#[derive(Default)]
pub(super) struct Positions(Vec<Span>);

struct Span {
    old: Range<usize>,
    new: Range<usize>,
}

impl Positions {
    fn copy(&mut self, old: Range<usize>, start: usize) {
        if old.is_empty() {
            return;
        }
        // Adjacent aligned words, including the unchanged ends of a
        // paragraph, only need one translation.
        if let Some(last) = self.0.last_mut()
            && last.old.end == old.start
            && last.new.end == start
        {
            last.new.end += old.len();
            last.old.end = old.end;
        } else {
            self.0.push(Span {
                new: start..start + old.len(),
                old,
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
            if old[a..b] == new[start..end] {
                map.copy(a..b, start);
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

    /// Anchor equal words first. In each remaining gap, align complete
    /// Unicode scalars using the same budget for the entire edit.
    pub(super) fn align(old: &Part<'_>, new: &Part<'_>, budget: &mut usize) -> Self {
        let mut map = Self::default();
        map.align_parts(*old, *new, budget, true);
        map.copy(old.end() - 1..old.end(), new.end() - 1);
        map
    }

    fn align_parts(&mut self, old: Part<'_>, new: Part<'_>, budget: &mut usize, words: bool) {
        let before = tokens(old.text, words);
        let after = tokens(new.text, words);
        let prefix = before
            .iter()
            .zip(&after)
            .take_while(|(a, b)| a.text == b.text)
            .count();
        let suffix = before[prefix..]
            .iter()
            .rev()
            .zip(after[prefix..].iter().rev())
            .take_while(|(a, b)| a.text == b.text)
            .count();
        let left = &before[prefix..before.len() - suffix];
        let right = &after[prefix..after.len() - suffix];
        if !left.is_empty()
            && !right.is_empty()
            && (left.len() + 1).saturating_mul(right.len() + 1) > *budget
        {
            let start = left[0].start;
            let (end, to) = (old.text.len(), new.text.len());
            let tail = before
                .get(before.len() - suffix)
                .map_or(0, |p| end - p.start);
            self.copy(old.start..old.start + start, new.start);
            self.0.push(Span {
                old: old.start + start..old.start + end - tail,
                new: new.start + start..new.start + to - tail,
            });
            self.copy(
                old.start + end - tail..old.start + end,
                new.start + to - tail,
            );
            return;
        }
        let matches = Matches::align(&before, &after, budget, words);
        let (mut x, mut next) = (0, 0);
        for (i, dest) in matches
            .to
            .iter()
            .copied()
            .chain([Some(after.len())])
            .enumerate()
        {
            let Some(j) = dest else { continue };
            let from = before.get(i).map_or(old.text.len(), |p| p.start);
            let to = after.get(j).map_or(new.text.len(), |p| p.start);
            // A moved word can cross the gap. Its characters already
            // belong to that word and cannot be reused here.
            if words && x < from && next < j && matches.free[next..j].iter().all(|&v| v) {
                let y = after[next].start;
                self.align_parts(
                    Part {
                        start: old.start + x,
                        text: &old.text[x..from],
                    },
                    Part {
                        start: new.start + y,
                        text: &new.text[y..to],
                    },
                    budget,
                    false,
                );
            }
            if let Some(part) = before.get(i) {
                x = from + part.text.len();
                next = next.max(j + 1);
                self.copy(old.start + from..old.start + x, new.start + to);
            }
        }
    }

    /// The first and last surviving positions of one half-open effect.
    pub(super) fn project(&self, a: usize, b: usize) -> Option<(usize, usize)> {
        let first = self.0.partition_point(|span| span.old.end <= a);
        let end = self.0.partition_point(|span| span.old.start < b);
        let spans = self.0.get(first..end)?;
        let (left, right) = (spans.first()?, spans.last()?);
        // For an unaligned middle, preserve offsets from the start and
        // clamp them inside the replacement. Exhaustion is not deletion.
        let start = (left.new.start + a.saturating_sub(left.old.start)).min(left.new.end - 1);
        let stop = if b >= right.old.end {
            right.new.end
        } else {
            (right.new.start + (b - right.old.start)).min(right.new.end)
        };
        (start < stop).then_some((start, stop))
    }
}

/// Keep letters and digits together. Delimiters and symbols are complete
/// Unicode scalars, so two emoji cannot share just a leading surrogate.
fn tokens(text: &[u16], group: bool) -> Vec<Part<'_>> {
    let mut words = Vec::new();
    let (mut start, mut at) = (0, 0);
    for c in char::decode_utf16(text.iter().copied()) {
        let c = c.unwrap_or(char::REPLACEMENT_CHARACTER);
        let end = at + c.len_utf16();
        if !group || !c.is_alphanumeric() {
            if start < at {
                words.push(Part {
                    start,
                    text: &text[start..at],
                });
            }
            words.push(Part {
                start: at,
                text: &text[at..end],
            });
            start = end;
        }
        at = end;
    }
    if start < at {
        words.push(Part {
            start,
            text: &text[start..],
        });
    }
    words
}
