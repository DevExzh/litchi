//! A position map is built once per edit, before projecting any effect.
//! Copied spans translate by a fixed offset. Touching a replacement
//! includes its whole new span. Deleted units have no entry.
use super::{MAX_CELLS, Matches, Part};
use std::ops::Range;

#[derive(Default)]
pub(super) struct Positions(Vec<Span>);

enum Kind {
    Copy,
    Replacement,
    Fragment,
}

struct Span {
    old: Range<usize>,
    new: Range<usize>,
    kind: Kind,
}

impl Positions {
    fn copy(&mut self, old: Range<usize>, start: usize) {
        if old.is_empty() {
            return;
        }
        // Adjacent aligned words, including the unchanged ends of a
        // paragraph, only need one translation.
        if let Some(last) = self.0.last_mut()
            && matches!(last.kind, Kind::Copy)
            && last.old.end == old.start
            && last.new.end == start
        {
            last.new.end += old.len();
            last.old.end = old.end;
        } else {
            self.0.push(Span {
                new: start..start + old.len(),
                old,
                kind: Kind::Copy,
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
                    kind: Kind::Replacement,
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

    /// Reuse paragraph alignment on complete words. No target positions
    /// participate in choosing which occurrence of a word survived.
    pub(super) fn align(old: &Part<'_>, new: &Part<'_>) -> Self {
        let mut map = Self::default();
        if old.text == new.text {
            map.copy(old.start..old.end(), new.start);
            return map;
        }
        let (before, after) = (words(old.text), words(new.text));
        let mut matches = Matches {
            old: &before,
            to: vec![None; before.len()],
            free: vec![true; after.len()],
        };
        matches.find(&after);
        for (part, dest) in before.iter().zip(matches.to) {
            if let Some(j) = dest {
                let start = old.start + part.start;
                map.copy(start..start + part.text.len(), new.start + after[j].start);
            }
        }
        if map.0.is_empty()
            && let Some(span) = fragment(old, new)
        {
            map.0.push(span);
        }
        map.copy(old.end() - 1..old.end(), new.end() - 1);
        map
    }

    /// The first and last surviving positions of one half-open effect.
    pub(super) fn project(&self, a: usize, b: usize) -> Option<(usize, usize)> {
        let first = self.0.partition_point(|span| span.old.end <= a);
        let end = self.0.partition_point(|span| span.old.start < b);
        let spans = self.0.get(first..end)?;
        let (left, right) = (spans.first()?, spans.last()?);
        let mut start = left.new.start;
        let mut stop = right.new.end;
        // An internal fragment of a rewritten word can carry a target
        // contained in it, but a shared letter cannot inherit a lost word.
        if matches!(left.kind, Kind::Fragment) && (a < left.old.start || b > left.old.end) {
            return None;
        }
        if !matches!(left.kind, Kind::Replacement) {
            start += a.saturating_sub(left.old.start);
        }
        if !matches!(right.kind, Kind::Replacement) {
            stop -= right.old.end.saturating_sub(b);
        }
        (start < stop).then_some((start, stop))
    }
}

/// Keep letters and digits together. Delimiters and symbols are complete
/// Unicode scalars, so two emoji cannot share just a leading surrogate.
fn words(text: &[u16]) -> Vec<Part<'_>> {
    let mut words = Vec::new();
    let (mut start, mut at) = (0, 0);
    for c in char::decode_utf16(text.iter().copied()) {
        let c = c.unwrap_or(char::REPLACEMENT_CHARACTER);
        let end = at + c.len_utf16();
        if !c.is_alphanumeric() {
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

/// When no word boundaries survive, align the longest continuous run
/// of characters. Equal runs favour the closest relative centre.
fn fragment(old: &Part<'_>, new: &Part<'_>) -> Option<Span> {
    let (a, b) = (old.text, new.text);
    if a.is_empty() || b.is_empty() || a.len().saturating_mul(b.len()) > MAX_CELLS {
        return None;
    }
    let mut row = vec![0; b.len() + 1];
    let mut best = None;
    let mut score = (0, std::cmp::Reverse(u64::MAX));
    for (i, &left) in a.iter().enumerate() {
        for (j, &right) in b.iter().enumerate().rev() {
            let n = if left == right {
                if row[j] == 0 && (0xdc00..=0xdfff).contains(&left) {
                    0
                } else {
                    row[j] + 1
                }
            } else {
                0
            };
            row[j + 1] = n;
            if n == 0 || n < score.0 || (0xd800..=0xdbff).contains(&left) {
                continue;
            }
            let (x, y) = (i + 1, j + 1);
            let distance =
                ((2 * x - n) as u64 * b.len() as u64).abs_diff((2 * y - n) as u64 * a.len() as u64);
            let key = (n, std::cmp::Reverse(distance));
            if key > score {
                score = key;
                best = Some(Span {
                    old: old.start + x - n..old.start + x,
                    new: new.start + y - n..new.start + y,
                    kind: Kind::Fragment,
                });
            }
        }
    }
    best
}
