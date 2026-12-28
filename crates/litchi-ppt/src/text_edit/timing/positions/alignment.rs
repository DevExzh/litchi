//! A position map is built once per edit, before projecting any effect.
//! Each span records the positions of surviving characters. An edit
//! can change the distance between them without creating new endpoints.
use super::MARK;
use std::{collections::HashMap, ops::Range};

#[derive(Default)]
pub(super) struct Positions {
    spans: Vec<Span>,
    by_destination: Vec<usize>,
}

struct Span {
    approximate: bool,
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
        if let Some(last) = self.spans.last_mut()
            && !last.approximate
            && last.old.end == old.start
            && last.new.end == start
        {
            last.new.end += old.len();
            last.old.end = old.end;
        } else {
            self.spans.push(Span {
                approximate: false,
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
                || old.get(a..b)?.contains(&MARK)
                || new.get(start..end)?.contains(&MARK)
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
        map.copy(from..old.len(), to);
        Some(map)
    }

    /// Match words, then individual characters inside unmatched gaps.
    /// The work allowance belongs to the shape, regardless of the order
    /// or number of its effects.
    pub(super) fn align(old: &[u16], new: &[u16]) -> Self {
        let mut map = Self::default();
        let mut budget = 1 << 20;
        let (before, after) = (paragraphs(old), paragraphs(new));
        let mut occurrences = HashMap::<&[u16], (Vec<usize>, Vec<usize>)>::new();
        for (i, line) in before.iter().enumerate() {
            occurrences.entry(&old[line.clone()]).or_default().0.push(i);
        }
        for (j, line) in after.iter().enumerate() {
            if let Some((_, dest)) = occurrences.get_mut(&new[line.clone()]) {
                dest.push(j);
            }
        }
        let mut taken = vec![false; after.len()];
        let mut matched = vec![None; before.len()];
        for (from, to) in occurrences.values() {
            let (mut x, mut y) = (from.as_slice(), to.as_slice());
            while let (Some(&i), Some(&j)) = (x.first(), y.first()) {
                // Repeated copies keep their order. On a local replacement,
                // prefer the copy still in place if there is a surplus.
                if x.len() > y.len() && i < j && x[..=x.len() - y.len()].binary_search(&j).is_ok() {
                    x = &x[1..];
                } else if y.len() > x.len()
                    && j < i
                    && y[..=y.len() - x.len()].binary_search(&i).is_ok()
                {
                    y = &y[1..];
                } else {
                    matched[i] = Some(j);
                    taken[j] = true;
                    x = &x[1..];
                    y = &y[1..];
                }
            }
        }
        let mut left = gaps(&before, matched.iter().map(Option::is_some));
        let mut right = gaps(&after, taken.into_iter());
        if left.iter().filter(|g| !g.is_empty()).count()
            == right.iter().filter(|g| !g.is_empty()).count()
        {
            left.retain(|g| !g.is_empty());
            right.retain(|g| !g.is_empty());
        }
        for (line, found) in before.into_iter().zip(matched) {
            if let Some(j) = found {
                map.copy(line, after[j].start);
            }
        }
        for (x, y) in left.into_iter().zip(right) {
            if !x.is_empty() && !y.is_empty() {
                map.align_parts(
                    Part {
                        text: &old[x.clone()],
                        start: x.start,
                    },
                    Part {
                        text: &new[y.clone()],
                        start: y.start,
                    },
                    &mut budget,
                    true,
                );
            }
        }
        map.spans.sort_unstable_by_key(|span| span.old.start);
        if map
            .spans
            .windows(2)
            .any(|pair| pair[0].new.start > pair[1].new.start)
        {
            map.by_destination = (0..map.spans.len()).collect();
            map.by_destination
                .sort_unstable_by_key(|&i| map.spans[i].new.start);
        }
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
        let start = before.get(prefix).map_or(old.text.len(), |p| p.start);
        let tail = before
            .get(before.len() - suffix)
            .map_or(0, |p| old.text.len() - p.start);
        let (end, to) = (old.text.len() - tail, new.text.len() - tail);
        self.copy(old.start..old.start + start, new.start);
        if start < end && start < to {
            let left = &before[prefix..before.len() - suffix];
            let right = &after[prefix..after.len() - suffix];
            let cells = (left.len() + 1).saturating_mul(right.len() + 1);
            if cells > *budget {
                self.spans.push(Span {
                    approximate: true,
                    old: old.start + start..old.start + end,
                    new: new.start + start..new.start + to,
                });
            } else {
                *budget -= cells;
                let (pairs, free) = common(left, right, cells, words);
                let (mut x, mut next) = (start, 0);
                for (i, dest) in pairs.into_iter().chain([Some(right.len())]).enumerate() {
                    let Some(j) = dest else { continue };
                    let from = left.get(i).map_or(end, |p| p.start);
                    let until = right.get(j).map_or(to, |p| p.start);
                    if words && x < from && next < j && free[next..j].iter().all(|&v| v) {
                        self.align_parts(
                            old.slice(x..from),
                            new.slice(right[next].start..until),
                            budget,
                            false,
                        );
                    }
                    if let Some(part) = left.get(i) {
                        x = from + part.text.len();
                        next = next.max(j + 1);
                        self.copy(old.start + from..old.start + x, new.start + until);
                    }
                }
            }
        }
        self.copy(old.start + end..old.start + old.text.len(), new.start + to);
    }

    /// The first and last surviving positions of one half-open effect.
    pub(super) fn project(&self, a: usize, b: usize) -> Option<(usize, usize, bool)> {
        if a >= b {
            return None;
        }
        let first = self.spans.partition_point(|span| span.old.end <= a);
        let end = self.spans.partition_point(|span| span.old.start < b);
        let spans = self.spans.get(first..end)?;
        let (mut left, mut right) = (spans.first()?, spans.last()?);
        if !self.by_destination.is_empty() && spans.len() > 1 {
            // Stay with the first surviving source span. Cross a gap in
            // the destination only if it contains no unselected text.
            let order = &self.by_destination;
            let at = order.partition_point(|&i| self.spans[i].new.start < left.new.start);
            right = left;
            for &i in order[..at].iter().rev() {
                let span = &self.spans[i];
                if left.old.start < a || span.old.end > b || span.old.end <= a {
                    break;
                }
                left = span;
            }
            for &i in &order[at + 1..] {
                let span = &self.spans[i];
                if right.old.end > b || span.old.start < a || span.old.start >= b {
                    break;
                }
                right = span;
            }
        }
        // For an unaligned middle, preserve offsets from the start and
        // clamp them inside the replacement. Exhaustion is not deletion.
        let start = (left.new.start + a.saturating_sub(left.old.start)).min(left.new.end - 1);
        let stop = if b >= right.old.end {
            right.new.end
        } else {
            (right.new.start + (b - right.old.start)).min(right.new.end)
        };
        (start < stop).then_some((start, stop, left.approximate || right.approximate))
    }
}

fn paragraphs(text: &[u16]) -> Vec<Range<usize>> {
    let mut at = 0;
    text.split_inclusive(|&c| c == MARK)
        .map(|line| {
            let start = at;
            at += line.len();
            start..at
        })
        .collect()
}

/// Only the text between intact paragraphs participates in word alignment.
fn gaps(parts: &[Range<usize>], matched: impl Iterator<Item = bool>) -> Vec<Range<usize>> {
    let mut gaps = Vec::new();
    let mut start = 0;
    for (line, taken) in parts.iter().zip(matched) {
        if taken {
            gaps.push(start..line.start);
            start = line.end;
        }
    }
    if let Some(last) = parts.last() {
        gaps.push(start..last.end);
    }
    gaps
}

struct Part<'a> {
    text: &'a [u16],
    start: usize,
}

impl Part<'_> {
    fn slice(&self, range: Range<usize>) -> Part<'_> {
        Part {
            start: self.start + range.start,
            text: &self.text[range],
        }
    }
}

/// The longest common subsequence, preferring nearby replacements in a
/// tie. Equal words which changed order can still carry their own ranges.
fn common(
    old: &[Part<'_>],
    new: &[Part<'_>],
    cells: usize,
    words: bool,
) -> (Vec<Option<usize>>, Vec<bool>) {
    let width = new.len() + 1;
    let mut pairs = vec![None; old.len()];
    let mut free = vec![true; new.len()];
    let mut score = vec![0u64; cells];
    // Give intact words priority over any number of breaks in this
    // gap. A space still follows a match or aligns inside a gap.
    let step = |i: usize, j: usize| {
        let part = old[i].text;
        if part != new[j].text {
            return u64::from(!words);
        }
        if !words {
            return old.len() as u64 + 1;
        }
        if matches!(part, [32 | 9 | MARK]) {
            return u64::from(part == [MARK]);
        }
        part.len() as u64 * (old.len() as u64 + 1)
    };
    for i in (0..old.len()).rev() {
        for j in (0..new.len()).rev() {
            let cell = i * width + j;
            score[cell] = (score[cell + width + 1] + step(i, j))
                .max(score[cell + width])
                .max(score[cell + 1]);
        }
    }
    let (mut i, mut j) = (0, 0);
    while i < old.len() && j < new.len() {
        let cell = i * width + j;
        let gain = step(i, j);
        if ((words && old[i].text != new[j].text)
            || (!words && j * 2 + old.len() < i * 2 + new.len()))
            && score[cell] == score[cell + 1]
        {
            j += 1;
        } else if score[cell] == score[cell + width + 1] + gain {
            if old[i].text == new[j].text {
                pairs[i] = Some(j);
                free[j] = false;
            }
            i += 1;
            j += 1;
        } else if score[cell] == score[cell + width] {
            i += 1;
        } else {
            j += 1;
        }
    }
    if words {
        for (i, slot) in pairs.iter_mut().enumerate() {
            if slot.is_none()
                && !matches!(old[i].text, [32 | 9 | MARK])
                && let Some(j) = (0..new.len()).find(|&j| free[j] && old[i].text == new[j].text)
            {
                *slot = Some(j);
                free[j] = false;
            }
        }
    }
    (pairs, free)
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
