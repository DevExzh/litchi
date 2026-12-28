//! A position map is built once per edit, before projecting any effect.
//! Each span records the positions of surviving characters. An edit
//! can change the distance between them without creating new endpoints.
use super::{MARK, myers, pairs};
use std::{collections::HashMap, ops::Range};

#[derive(Default)]
pub(super) struct Positions {
    spans: Vec<Span>,
    through: Vec<usize>,
}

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
        if let Some(last) = self.spans.last_mut()
            && last.old.end == old.start
            && last.new.end == start
        {
            last.new.end += old.len();
            last.old.end = old.end;
        } else {
            self.spans.push(Span {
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

    fn keep(&mut self, a: Range<usize>, b: usize, gaps: Vec<myers::Gap>) {
        let (mut from, mut to) = (a.start, b);
        for (left, right) in gaps {
            self.copy(from..a.start + left.start, to);
            from = a.start + left.end;
            to = b + right.end;
        }
        self.copy(from..a.end, to);
    }

    fn local(old: &[u16], new: &[u16]) -> Option<Self> {
        let mut map = Self::default();
        let (a, b) = myers::middle(old, new);
        map.copy(0..a.start, 0);
        if !a.is_empty() && !b.is_empty() {
            let (x, y) = (&old[a.clone()], &new[b.clone()]);
            let space = |u: u16| char::from_u32(u.into()).is_some_and(char::is_whitespace);
            let visible = |u: &&u16| !space(**u);
            myers::work(x.len() + y.len());
            if x.iter().filter(visible).eq(y.iter().filter(visible)) {
                // Equal numbers of identical text characters, with only
                // separator changes. An extra blank line shifts the next
                // word but cannot exchange two identical occurrences.
                let (mut i, mut j) = (0, 0);
                while i < x.len() && j < y.len() {
                    if x[i] == y[j] || space(x[i]) && space(y[j]) {
                        map.copy(a.start + i..a.start + i + 1, b.start + j);
                        i += 1;
                        j += 1;
                    } else if space(x[i]) {
                        i += 1;
                    } else {
                        j += 1;
                    }
                }
            } else {
                let changes = myers::characters(x, y)?;
                if changes.len() > 4 {
                    return None;
                }
                map.keep(a.clone(), b.start, changes);
            }
        }
        map.copy(a.end..old.len(), b.end);
        Some(map)
    }

    pub(super) fn align(old: &[u16], new: &[u16]) -> Self {
        if let Some(map) = Self::local(old, new) {
            return map;
        }
        let mut map = Self::default();
        for (from, to) in pairs::paragraphs(old, new) {
            let (a, b) = (&old[from.clone()], &new[to.clone()]);
            let (l, r) = myers::middle(a, b);
            map.copy(from.start..from.start + l.start, to.start);
            if !l.is_empty() && !r.is_empty() {
                map.words(
                    &a[l.clone()],
                    &b[r.clone()],
                    from.start + l.start,
                    to.start + r.start,
                );
            }
            map.copy(from.start + l.end..from.end, to.start + r.end);
        }
        if map
            .spans
            .windows(2)
            .any(|p| p[0].new.start > p[1].new.start)
        {
            // A source range cannot cross a move into unrelated text.
            // Index the end of each contiguous piece once for all effects.
            let mut order: Vec<_> = (0..map.spans.len()).collect();
            order.sort_unstable_by_key(|&i| map.spans[i].new.start);
            map.through = (0..map.spans.len()).collect();
            for pair in order.windows(2).rev() {
                if pair[0] + 1 == pair[1] {
                    map.through[pair[0]] = map.through[pair[1]];
                }
            }
        }
        map
    }

    fn words(&mut self, old: &[u16], new: &[u16], x: usize, y: usize) {
        let mut index = HashMap::new();
        let (a, left) = pairs::tokens(old, &mut index);
        let (b, right) = pairs::tokens(new, &mut index);
        let Some(groups) = myers::diff(&a, &b) else {
            return;
        };
        let (mut i, mut j) = (0, 0);
        for (l, r) in groups {
            let (from, to) = (left[l.start]..left[l.end], right[r.start]..right[r.end]);
            self.copy(x + i..x + from.start, y + j);
            if !from.is_empty()
                && !to.is_empty()
                && let Some(gaps) = myers::characters(&old[from.clone()], &new[to.clone()])
            {
                self.keep(x + from.start..x + from.end, y + to.start, gaps);
            }
            (i, j) = (from.end, to.end);
        }
        self.copy(x + i..x + old.len(), y + j);
    }

    pub(super) fn aligned(&self) -> impl Iterator<Item = (usize, usize)> + '_ {
        self.spans
            .iter()
            .flat_map(|s| s.old.clone().zip(s.new.clone()))
    }

    /// The first and last surviving positions of one half-open effect.
    pub(super) fn project(&self, a: usize, b: usize) -> Option<(usize, usize)> {
        if a >= b {
            return None;
        }
        let first = self.spans.partition_point(|span| span.old.end <= a);
        let end = self.spans.partition_point(|span| span.old.start < b);
        if first >= end {
            return None;
        }
        let left = &self.spans[first];
        let last = self.through.get(first).map_or(end - 1, |&i| i.min(end - 1));
        let right = &self.spans[last];
        let start = left.new.start + a.saturating_sub(left.old.start);
        let stop = right.new.end - right.old.end.saturating_sub(b);
        Some((start, stop))
    }
}
