//! Where each paragraph of a text body goes when the text is replaced.
//!
//! Find matches supply exact offsets. Other edits pair paragraphs and
//! align their words once. Both produce spans in original UTF-16 order
//! that all effects on the same text share.
use std::ops::Range;
mod positions;
use positions::Positions;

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
) -> Option<Vec<Option<(usize, usize)>>> {
    let exact = if edits.is_empty() {
        None
    } else {
        Some(Positions::exact(old, new, edits)?)
    };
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
    let mut budget = MAX_CELLS;
    let places = if exact.is_some() {
        (0..old.len()).map(Some).collect()
    } else {
        destinations(&old, &new, &mut timed, &mut budget)
    };
    // The mark is storage for a paragraph effect, not a surviving
    // character. PowerPoint drops effects on newly emptied paragraphs.
    let mut aligned = Vec::new();
    aligned.resize_with(old.len(), std::cell::OnceCell::new);
    let mut inside = |i: usize, a, b| {
        let from = &old[i];
        let to = new.get(places[i]?)?;
        if from.text == to.text {
            return Some(Some((
                to.start + (a - from.start),
                to.start + (b - from.start),
            )));
        }
        if to
            .text
            .iter()
            .all(|&u| char::from_u32(u32::from(u)).is_some_and(char::is_whitespace))
        {
            return Some(None);
        }
        if a == from.start && b + 1 >= from.end() {
            return Some(Some((to.start, to.end())));
        }
        let map = exact
            .as_ref()
            .unwrap_or_else(|| aligned[i].get_or_init(|| Positions::align(from, to, &mut budget)));
        let mark = b == from.end() && a + 1 < b;
        Some(
            map.project(a, b - usize::from(mark))
                .map(|(x, y)| (x, y + usize::from(mark && y + 1 == to.end()))),
        )
    };
    ranges
        .iter()
        .map(|&(a, b)| {
            let (i, k) = ends(&(a, b))?;
            let first = inside(i, a, b.min(old[i].end()))?;
            if i == k {
                return Some(first);
            }
            let last = inside(k, a.max(old[k].start), b)?;
            match (first, last) {
                (Some((x, _)), Some((_, y))) => (x < y).then_some(Some((x, y))),
                _ => Some(first.or(last)),
            }
        })
        .collect()
}

fn destinations(
    old: &[Part<'_>],
    new: &[Part<'_>],
    timed: &mut [bool],
    budget: &mut usize,
) -> Vec<Option<usize>> {
    let matches = Matches::align(old, new, budget, true);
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
    places
}

struct Matches<'a> {
    old: &'a [Part<'a>],
    /// The new place of each old paragraph that survived.
    to: Vec<Option<usize>>,
    /// New paragraphs that are no old one.
    free: Vec<bool>,
}

impl<'a> Matches<'a> {
    fn align(old: &'a [Part<'a>], new: &[Part<'_>], budget: &mut usize, moves: bool) -> Self {
        let mut matches = Self {
            old,
            to: vec![None; old.len()],
            free: vec![true; new.len()],
        };
        matches.find(new, budget, moves);
        matches
    }

    fn pair(&mut self, i: usize, j: usize) {
        self.to[i] = Some(j);
        self.free[j] = false;
    }

    fn find(&mut self, new: &[Part<'_>], budget: &mut usize, moves: bool) {
        let old = self.old;
        // When the entire body is cleared, no old blank line can claim
        // the sole remaining paragraph ahead of the other paragraphs.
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
        self.common(&old[start..n], &new[start..m], start, budget, !moves);
        if !moves {
            return;
        }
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
        // Keep matching bounded even when many different words hash
        // to the same slot.
        let mut probes = old.len().saturating_add(slots);
        for i in start..n {
            let text = self.old[i].text;
            if self.to[i].is_some() || text.is_empty() {
                continue;
            }
            let mut link = head(text);
            while let Some(part) = new.get(links[link]) {
                if probes == 0 {
                    return;
                }
                probes -= 1;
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
    fn common(
        &mut self,
        old: &[Part<'_>],
        new: &[Part<'_>],
        at: usize,
        budget: &mut usize,
        centre: bool,
    ) {
        let width = new.len() + 1;
        let cells = (old.len() + 1).saturating_mul(width);
        if cells > *budget {
            return;
        }
        *budget -= cells;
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
            // Within a changed word, break equal alignments toward
            // the centre of the gap, including repeated substrings.
            if centre && j * 2 + old.len() < i * 2 + new.len() && score[cell] == score[cell + 1] {
                j += 1;
            } else if score[cell] == score[cell + width + 1] + gain {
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
