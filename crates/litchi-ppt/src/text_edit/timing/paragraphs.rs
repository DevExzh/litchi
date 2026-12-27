//! Where each paragraph of a text body goes when the text is replaced.
//!
//! Every edit of a text uses this one mapping, so the same resulting text
//! gives the same targets, whether it was written as a whole or paragraph
//! by paragraph.
use std::ops::Range;

const MARK: u16 = 13;

/// The longest common subsequence takes this many steps at most. Longer
/// bodies keep their equal start and end in order. The paragraphs between
/// those are matched by their text alone.
const MAX_CELLS: usize = 1 << 20;

/// A paragraph without its mark, and the position where it starts.
#[derive(Clone, Copy)]
struct Part<'a> {
    text: &'a [u16],
    start: usize,
}

impl Part<'_> {
    /// The paragraph and its mark. The last mark is implicit in the text.
    fn end(&self) -> usize {
        self.start + self.text.len() + 1
    }
}

fn parts(units: &[u16]) -> Vec<Part<'_>> {
    let mut start = 0;
    units
        .split(|&c| c == MARK)
        .map(|text| {
            let part = Part { text, start };
            start = part.end();
            part
        })
        .collect()
}

/// Map half-open ranges of `old` to the same paragraphs of `new`. A range
/// whose paragraph is gone has no counterpart.
pub(super) fn follow(
    old: &[u16],
    new: &[u16],
    ranges: &[(usize, usize)],
) -> Vec<Option<(usize, usize)>> {
    let (old, new) = (parts(old), parts(new));
    // The first and last paragraph of each range.
    let ends: Vec<_> = ranges
        .iter()
        .map(|&(a, b)| {
            let at = |pos| old.partition_point(|p| p.end() <= pos);
            (a < b && at(b - 1) < old.len()).then(|| (at(a), at(b - 1)))
        })
        .collect();
    let mut timed = vec![false; old.len()];
    for &(i, k) in ends.iter().flatten() {
        timed[i] = true;
        timed[k] = true;
    }
    let matches = Matches::new(&old, &new);
    let mut places = matches.to.clone();
    for i in 0..old.len() {
        if timed[i] && places[i].is_none() {
            places[i] = matches.replacement(i).or_else(|| {
                // Which one of several equal neighbours was removed cannot
                // be seen. Let one without an effect go.
                let same = |k: &usize| old[*k].text == old[i].text;
                let spare = |k: &usize| !timed[*k] && matches.to[*k].is_some();
                let k = (0..i)
                    .rev()
                    .take_while(same)
                    .find(spare)
                    .or_else(|| (i + 1..old.len()).take_while(same).find(spare))?;
                timed[k] = true;
                matches.to[k]
            });
        }
    }
    ranges
        .iter()
        .zip(ends)
        .map(|(&(a, b), ends)| {
            let (i, k) = ends?;
            let (first, last) = (&new[places[i]?], &new[places[k]?]);
            let (from, to) = (&old[i], &old[k]);
            let whole = (first.start, last.end());
            let (left, right) = if i == k {
                inside(from, first, a, b).unwrap_or(whole)
            } else {
                // An unchanged paragraph can keep a range that starts or
                // ends within it.
                (
                    inside(from, first, a, from.end()).unwrap_or(whole).0,
                    inside(to, last, to.start, b).unwrap_or(whole).1,
                )
            };
            (left < right).then_some((left, right))
        })
        .collect()
}

/// The place of `a..b` within its paragraph if that text did not change.
fn inside(old: &Part<'_>, new: &Part<'_>, a: usize, b: usize) -> Option<(usize, usize)> {
    let changed = old.text != new.text;
    if changed && a == old.start && b + 1 >= old.end() {
        return None;
    }
    let equal = |(l, r): &(&u16, &u16)| l == r;
    let (before, after) = (old.text.iter(), new.text.iter());
    let prefix = before.clone().zip(after.clone()).take_while(equal).count();
    let suffix = before.rev().zip(after.rev()).take_while(equal).count();
    if !changed || b - old.start <= prefix {
        Some((new.start + (a - old.start), new.start + (b - old.start)))
    } else if old.end() - a <= suffix + 1 {
        Some((new.end() - (old.end() - a), new.end() - (old.end() - b)))
    } else {
        None
    }
}

struct Matches<'a> {
    old: &'a [Part<'a>],
    /// The new place of each old paragraph that survived.
    to: Vec<Option<usize>>,
    /// New paragraphs that are no old one.
    free: Vec<bool>,
}

impl<'a> Matches<'a> {
    fn new(old: &'a [Part<'a>], new: &[Part<'_>]) -> Self {
        let equal = |(l, r): &(&Part<'_>, &Part<'_>)| l.text == r.text;
        let start = old.iter().zip(new).take_while(equal).count();
        let end = old[start..]
            .iter()
            .rev()
            .zip(new[start..].iter().rev())
            .take_while(equal)
            .count();
        let (n, m) = (old.len() - end, new.len() - end);
        let mut pairs: Vec<_> = (0..start)
            .map(|i| (i, i))
            .chain((0..end).map(|i| (n + i, m + i)))
            .collect();
        common(&old[start..n], &new[start..m], start, &mut pairs);
        let mut found = Self {
            old,
            to: vec![None; old.len()],
            free: vec![true; new.len()],
        };
        for (i, j) in pairs {
            found.to[i] = Some(j);
            found.free[j] = false;
        }
        // The others with an equal text moved. The sort is stable, so
        // repeated ones keep their sequence.
        let mut left: Vec<_> = (start..n)
            .filter(|&i| found.to[i].is_none() && !old[i].text.is_empty())
            .collect();
        let mut right: Vec<_> = (start..m).filter(|&j| found.free[j]).collect();
        left.sort_by_key(|&i| old[i].text);
        right.sort_by_key(|&j| new[j].text);
        let mut right = right.into_iter().peekable();
        for i in left {
            while right.next_if(|&j| new[j].text < old[i].text).is_some() {}
            if let Some(j) = right.next_if(|&j| new[j].text == old[i].text) {
                found.to[i] = Some(j);
                found.free[j] = false;
            }
        }
        found
    }

    /// Pair a changed paragraph by its position between the nearest
    /// matches. The last new one takes the rest when there are fewer.
    fn replacement(&self, i: usize) -> Option<usize> {
        // Blank lines are weak evidence. Look past them if nothing is left
        // between them.
        [false, true].into_iter().find_map(|past_blank| {
            let fixed =
                |k: &usize| self.to[*k].is_some() && !(past_blank && self.old[*k].text.is_empty());
            let before = (0..i).rev().find(fixed);
            let after = (i + 1..self.old.len()).find(fixed);
            let first = before.map_or(0, |k| k + 1);
            let rank = (first..i).filter(|&k| self.to[k].is_none()).count();
            let low = before.and_then(|k| self.to[k]).map_or(0, |j| j + 1);
            let high = after.and_then(|k| self.to[k]).unwrap_or(self.free.len());
            if low <= high {
                return self.pick(low..high, rank);
            }
            // The neighbours changed places. Stay next to one of them.
            let run = |j: &usize| self.free[*j];
            let end = low + (low..self.free.len()).take_while(run).count();
            let start = high - (0..high).rev().take_while(run).count();
            self.pick(low..end, rank)
                .or_else(|| self.pick(start..high, rank))
        })
    }

    fn pick(&self, range: Range<usize>, rank: usize) -> Option<usize> {
        range.filter(|&j| self.free[j]).take(rank + 1).last()
    }
}

/// The longest common subsequence. Of several, take the one that leaves the
/// most changed paragraphs with a counterpart between two matches.
fn common(old: &[Part<'_>], new: &[Part<'_>], at: usize, pairs: &mut Vec<(usize, usize)>) {
    let width = new.len() + 1;
    let cells = (old.len() + 1).saturating_mul(width);
    if old.is_empty() || new.is_empty() || cells > MAX_CELLS {
        return;
    }
    let equal = old.len() as u32 + 1;
    let mut score = vec![0u32; cells];
    let step = |i: usize, j: usize| {
        if old[i].text == new[j].text { equal } else { 1 }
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
        if score[cell] == score[cell + width + 1] + gain {
            if gain == equal {
                pairs.push((at + i, at + j));
            }
            i += 1;
            j += 1;
        } else if score[cell] == score[cell + width] {
            i += 1;
        } else {
            j += 1;
        }
    }
}

#[cfg(test)]
mod tests;
