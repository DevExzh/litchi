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

/// The end of a list of paragraphs.
const NONE: usize = usize::MAX;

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
pub(super) fn follow_matches(
    old: &[u16],
    new: &[u16],
    ranges: &[(usize, usize)],
    edits: &[(usize, usize, usize)],
) -> Vec<Option<(usize, usize)>> {
    let (old, new) = (parts(old), parts(new));
    // The first and last paragraph of a range.
    let ends = |&(a, b): &(usize, usize)| {
        let k = old.partition_point(|p| p.end() < b);
        (a < b && k < old.len()).then(|| (old[..k].partition_point(|p| p.end() <= a), k))
    };
    let mut timed = vec![false; old.len()];
    for range in ranges {
        if let Some((i, k)) = ends(range) {
            timed[i] = true;
            timed[k] = true;
        }
    }
    let mut matches = Matches {
        old: &old,
        to: vec![None; old.len()],
        free: vec![true; new.len()],
    };
    matches.find(&new);
    let mut places = matches.to.clone();
    for i in 0..old.len() {
        if timed[i] && places[i].is_none() {
            places[i] = matches.replacement(i).or_else(|| {
                // Which one of several equal neighbours was removed cannot
                // be seen. Let one without an effect go.
                let same = |k: usize| old[k].text == old[i].text;
                let mut first = i;
                while first > 0 && same(first - 1) {
                    first -= 1;
                }
                let k = (first..old.len())
                    .take_while(|&k| same(k))
                    .find(|&k| !timed[k] && matches.to[k].is_some())?;
                timed[k] = true;
                matches.to[k]
            });
        }
    }
    let place = |range: &(usize, usize)| {
        let (a, b) = *range;
        let (i, k) = ends(range)?;
        let (first, last) = (&new[places[i]?], &new[places[k]?]);
        let (from, to) = (&old[i], &old[k]);
        // An unchanged paragraph can keep a range that starts or ends
        // within it.
        if i == k {
            return Some(inside(from, first, a, b, edits).unwrap_or((first.start, first.end())));
        }
        let (left, right) = (
            inside(from, first, a, b.min(from.end()), edits),
            inside(to, last, a.max(to.start), b, edits),
        );
        let (left, right) = (
            left.map_or(first.start, |r| r.0),
            right.map_or(last.end(), |r| r.1),
        );
        (left < right).then_some((left, right))
    };
    ranges.iter().map(place).collect()
}

/// The place of `a..b` within its paragraph if that text did not change.
fn inside(
    old: &Part<'_>,
    new: &Part<'_>,
    a: usize,
    b: usize,
    edits: &[(usize, usize, usize)],
) -> Option<(usize, usize)> {
    let changed = old.text != new.text;
    if changed && a == old.start && b + 1 >= old.end() {
        return None;
    }
    if changed && !edits.is_empty() {
        // The previous match's new end already includes every earlier
        // width change. The next match must start beyond this word.
        let n = edits.partition_point(|&(_, end, _)| end <= a);
        if edits.get(n).is_none_or(|&(start, _, _)| b <= start) {
            let (_, end, to) = n.checked_sub(1).map_or((0, 0, 0), |i| edits[i]);
            let left = to.checked_add(a.checked_sub(end)?)?;
            let right = left.checked_add(b - a)?;
            if let Some(word) = old.text.get(a - old.start..b - old.start)
                && left >= new.start
                && new.text.get(left - new.start..right - new.start) == Some(word)
            {
                return Some((left, right));
            }
        }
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
        // The common ends already have owners. A duplicate there cannot
        // stand in for a word removed from the middle.
        let from = old.text.get(prefix..old.text.len() - suffix)?;
        let to = new.text.get(prefix..new.text.len() - suffix)?;
        let at = (a - old.start).checked_sub(prefix)?;
        let word = from.get(at..at + (b - a))?;
        let start = new.start + prefix + interior(from, to, at, word)?;
        Some((start, start + word.len()))
    }
}

/// Find the intact range with the most surviving text on either side.
/// Each insertion and deletion advances only its own UTF-16 cursor. This
/// also works when several replacements have already been joined into a
/// single new paragraph, as in a stored text edit.
fn interior(old: &[u16], new: &[u16], at: usize, word: &[u16]) -> Option<usize> {
    let last = new.len().checked_sub(word.len())?;
    if word.is_empty() {
        return None;
    }
    // A single occurrence needs no alignment table.
    let mut hits = new
        .windows(word.len())
        .enumerate()
        .filter(|(_, part)| *part == word);
    let (first, _) = hits.next()?;
    if hits.next().is_none() {
        return Some(first);
    }
    let (left, right) = (&old[..at], &old[at + word.len()..]);
    let mut before = vec![0; last + 1];
    let mut after = vec![0; last + 1];
    // Use the same work bound as paragraph matching. Long paragraphs
    // compare the immediate context instead of building a large table.
    let context = MAX_CELLS / (last + 1);
    let score = |row: &mut [usize], text: &[u16], reverse: bool| {
        let n = text.len().min(context);
        for i in 0..n {
            let unit = text[if reverse {
                n - 1 - i
            } else {
                text.len() - n + i
            }];
            let (mut diagonal, mut previous) = (0, 0);
            for (j, cell) in row[1..].iter_mut().enumerate() {
                let other = new[if reverse { new.len() - 1 - j } else { j }];
                previous = if unit == other {
                    diagonal + 1
                } else {
                    previous.max(*cell)
                };
                diagonal = *cell;
                *cell = previous;
            }
        }
    };
    score(&mut before, left, false);
    score(&mut after, right, true);
    let mut best = None;
    for (j, text) in new.windows(word.len()).enumerate() {
        if text == word {
            let key = (
                before[j] + after[last - j],
                // Equal context favours the same relative position between
                // anchors, even if both sides have grown.
                std::cmp::Reverse(
                    (at as u64 * last as u64).abs_diff(j as u64 * (old.len() - word.len()) as u64),
                ),
            );
            if best.is_none_or(|(prior, _)| key > prior) {
                best = Some((key, j));
            }
        }
    }
    best.map(|(_, j)| j)
}

struct Matches<'a> {
    old: &'a [Part<'a>],
    /// The new place of each old paragraph that survived.
    to: Vec<Option<usize>>,
    /// New paragraphs that are no old one.
    free: Vec<bool>,
}

impl Matches<'_> {
    fn pair(&mut self, i: usize, j: usize) {
        self.to[i] = Some(j);
        self.free[j] = false;
    }

    fn find(&mut self, new: &[Part<'_>]) {
        let old = self.old;
        // A cleared body keeps one blank line for every effect. No old blank
        // line may claim it.
        if let [part] = new
            && part.text.is_empty()
        {
            return;
        }
        let (mut start, mut n, mut m) = (0, old.len(), new.len());
        while start < n.min(m) && old[start].text == new[start].text {
            self.pair(start, start);
            start += 1;
        }
        while start < n.min(m) && old[n - 1].text == new[m - 1].text {
            n -= 1;
            m -= 1;
            self.pair(n, m);
        }
        if start == n || start == m {
            return;
        }
        self.common(&old[start..n], &new[start..m], start);
        // The others with an equal text moved. Each list holds the free new
        // paragraphs of one hash in their sequence, so repeated texts are
        // taken in that sequence too. The heads of the lists follow the
        // links of the paragraphs.
        let slots = m - start;
        let mut links = vec![NONE; new.len() + slots];
        let head = |text: &[u16]| {
            let mix = |h: usize, &c: &u16| h.wrapping_mul(31).wrapping_add(usize::from(c));
            new.len() + text.iter().fold(0, mix) % slots
        };
        for j in (start..m).rev() {
            if self.free[j] {
                let head = head(new[j].text);
                links[j] = links[head];
                links[head] = j;
            }
        }
        for i in start..n {
            let text = self.old[i].text;
            if self.to[i].is_some() || text.is_empty() {
                continue;
            }
            let mut link = head(text);
            while let Some(part) = new.get(links[link]) {
                let j = links[link];
                if part.text == text {
                    links[link] = links[j];
                    self.pair(i, j);
                    break;
                }
                link = j;
            }
        }
    }

    /// The longest common subsequence. Of several, take the one that leaves
    /// the most changed paragraphs with a counterpart between two matches.
    fn common(&mut self, old: &[Part<'_>], new: &[Part<'_>], at: usize) {
        let width = new.len() + 1;
        let cells = (old.len() + 1).saturating_mul(width);
        if cells > MAX_CELLS {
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
                    self.pair(at + i, at + j);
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

    /// Pair a changed paragraph by its position between the nearest
    /// matches. The last new one takes the rest when there are fewer.
    fn replacement(&self, i: usize) -> Option<usize> {
        // Blank lines are weak evidence. Look past them if nothing is left
        // between them.
        self.between(i, false).or_else(|| self.between(i, true))
    }

    fn between(&self, i: usize, past_blank: bool) -> Option<usize> {
        let fixed = |k: usize| self.to[k].filter(|_| !(past_blank && self.old[k].text.is_empty()));
        let (mut low, mut rank) = (0, 0);
        for k in (0..i).rev() {
            if let Some(j) = fixed(k) {
                low = j + 1;
                break;
            }
            rank += usize::from(self.to[k].is_none());
        }
        let high = (i + 1..self.old.len())
            .find_map(fixed)
            .unwrap_or(self.free.len());
        if low <= high {
            return self.pick(low..high, rank);
        }
        // The neighbours changed places. Stay next to one of them.
        let run = |j: &usize| self.free[*j];
        let end = low + (low..self.free.len()).take_while(run).count();
        let start = high - (0..high).rev().take_while(run).count();
        self.pick(low..end, rank)
            .or_else(|| self.pick(start..high, rank))
    }

    fn pick(&self, range: Range<usize>, rank: usize) -> Option<usize> {
        let mut found = None;
        let mut seen = 0;
        for j in range {
            if self.free[j] && seen <= rank {
                found = Some(j);
                seen += 1;
            }
        }
        found
    }
}

#[cfg(test)]
mod tests;
