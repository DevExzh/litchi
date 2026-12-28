//! A position map is built once per edit, before projecting any effect.
//! Each span records the positions of surviving characters. An edit
//! can change the distance between them without creating new endpoints.
use super::{MARK, myers};
use std::{collections::HashMap, ops::Range};

#[derive(Default)]
pub(super) struct Positions {
    spans: Vec<Span>,
    by_destination: Vec<usize>,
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
            if x.len() == y.len()
                && x.iter()
                    .zip(y)
                    .all(|(&l, &r)| l == r || space(l) && space(r))
            {
                map.copy(a.clone(), b.start);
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

    /// Move intact paragraphs, including their marks, before looking
    /// for words in the remaining text.
    pub(super) fn align(old: &[u16], new: &[u16]) -> Self {
        if let Some(local) = Self::local(old, new) {
            return local;
        }
        let mut map = Self::default();
        let (before, after) = (paragraphs(old), paragraphs(new));
        // Index the source occurrences as queues. The second entry
        // counts remaining copies in the destination. Only identical
        // lines share a queue, including their paragraph mark.
        let mut lines = HashMap::with_capacity(before.len());
        let mut next = vec![before.len(); before.len()];
        let mut copies = vec![0; before.len() + 1];
        for (i, line) in before.iter().enumerate().rev() {
            let (head, _) = lines
                .entry(&old[line.clone()])
                .or_insert((before.len(), 0usize));
            next[i] = *head;
            copies[i] = copies[*head] + 1;
            *head = i;
        }
        for line in &after {
            if let Some((_, count)) = lines.get_mut(&new[line.clone()]) {
                *count += 1;
            }
        }
        let mut taken = vec![false; after.len()];
        let mut matched = vec![None; before.len()];
        for (j, line) in after.iter().enumerate() {
            let text = &new[line.clone()];
            let Some((i, count)) = lines.get_mut(text) else {
                continue;
            };
            if *i == before.len() {
                continue;
            }
            // If a local edit replaced one repeated copy, keep the
            // others at their positions without changing their order.
            if *i < j
                && copies.get(j).is_some_and(|n| *n >= *count)
                && old[before[j].clone()] == *text
            {
                *i = j;
            }
            *count -= 1;
            if j < *i
                && *count >= copies[*i]
                && after.get(*i).is_some_and(|p| new[p.clone()] == *text)
            {
                continue;
            }
            matched[*i] = Some(j);
            taken[j] = true;
            *i = next[*i];
        }
        for (line, &found) in before.iter().zip(&matched) {
            if let Some(j) = found {
                map.copy(line.clone(), after[j].start);
            }
        }

        // Intact lines can divide the remaining text differently on
        // the two sides. Compare the remainder in source order and
        // translate surviving runs back to their actual positions.
        let left = gaps(&before, matched.iter().map(Option::is_some));
        let right = gaps(&after, taken.into_iter());
        if left.len() == right.len() {
            for (x, y) in left.into_iter().zip(right) {
                map.align_words(old, new, x, y, false);
            }
        } else if !left.is_empty() && !right.is_empty() {
            let (a, x) = compact(old, left);
            let (b, y) = compact(new, right);
            let mut edits = Self::default();
            edits.align_words(&a, &b, 0..a.len(), 0..b.len(), false);
            for span in edits.spans {
                for (i, j) in span.old.zip(span.new) {
                    map.copy(x[i]..x[i] + 1, y[j]);
                }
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

    fn align_words(
        &mut self,
        old: &[u16],
        new: &[u16],
        from: Range<usize>,
        to: Range<usize>,
        subwords: bool,
    ) {
        let before = tokens(old, from, subwords);
        let after = tokens(new, to, subwords);
        let mut gaps = vec![(&before[..], &after[..])];
        while let Some((mut left, mut right)) = gaps.pop() {
            while let (Some(a), Some(b)) = (left.first(), right.first()) {
                if a.text != b.text {
                    break;
                }
                self.copy(a.range(), b.start);
                left = &left[1..];
                right = &right[1..];
            }
            let tail = left
                .iter()
                .rev()
                .zip(right.iter().rev())
                .take_while(|(a, b)| a.text == b.text)
                .count();
            if tail > 0 {
                self.copy(
                    left[left.len() - tail].start..left.last().unwrap().range().end,
                    right[right.len() - tail].start,
                );
                left = &left[..left.len() - tail];
                right = &right[..right.len() - tail];
            }
            if left.is_empty() || right.is_empty() {
                continue;
            }
            let pairs = anchors(left, right, subwords);
            if pairs.is_empty() {
                // No word survived here. Keep common character edges
                // (a change within one word) and surviving paragraph marks.
                let a = &old[left[0].start..left.last().unwrap().range().end];
                let b = &new[right[0].start..right.last().unwrap().range().end];
                // A script without spaces or an uninterrupted run can
                // contain several changes inside one lexical token.
                if !subwords
                    && ((left.len() == 1 && right.len() == 1)
                        || (a.iter().any(|&u| u >= 128) && b.iter().any(|&u| u >= 128)))
                {
                    self.align_words(
                        old,
                        new,
                        left[0].start..left[0].start + a.len(),
                        right[0].start..right[0].start + b.len(),
                        true,
                    );
                    continue;
                }
                let front = shared(a, b, false);
                let back = shared(&a[front..], &b[front..], true);
                let (x, y) = (left[0].start, right[0].start);
                self.copy(x..x + front, y);
                let marks = |(i, &u): (usize, &u16)| (u == MARK).then_some(i);
                let left_marks = a[front..a.len() - back]
                    .iter()
                    .enumerate()
                    .filter_map(marks);
                let right_marks = b[front..b.len() - back]
                    .iter()
                    .enumerate()
                    .filter_map(marks);
                for (i, j) in left_marks.zip(right_marks) {
                    let at = x + front + i;
                    self.copy(at..at + 1, y + front + j);
                }
                self.copy(x + a.len() - back..x + a.len(), y + b.len() - back);
                continue;
            }
            let (mut a, mut b) = (0, 0);
            for (i, j) in pairs {
                if a < i && b < j {
                    let from = left[a].start..left[i].start;
                    let to = right[b].start..right[j].start;
                    if old[from.clone()] == new[to.clone()] {
                        self.copy(from, to.start);
                    } else {
                        gaps.push((&left[a..i], &right[b..j]));
                    }
                }
                self.copy(left[i].range(), right[j].start);
                (a, b) = (i + 1, j + 1);
            }
            if a < left.len() && b < right.len() {
                gaps.push((&left[a..], &right[b..]));
            }
        }
    }

    /// The first and last surviving positions of one half-open effect.
    pub(super) fn project(&self, a: usize, b: usize) -> Option<(usize, usize)> {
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
        let start = left.new.start + a.saturating_sub(left.old.start);
        let stop = right.new.end - right.old.end.saturating_sub(b);
        Some((start, stop))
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
            if start < line.start {
                gaps.push(start..line.start);
            }
            start = line.end;
        }
    }
    if let Some(last) = parts.last()
        && start < last.end
    {
        gaps.push(start..last.end);
    }
    gaps
}

// An unmatched blank line has no words to carry across a moved
// paragraph. Its mark would otherwise steal a neighbouring line's end.
fn compact(text: &[u16], gaps: Vec<Range<usize>>) -> (Vec<u16>, Vec<usize>) {
    gaps.into_iter()
        .filter(|g| text[g.clone()].iter().any(|&u| u != MARK))
        .flatten()
        .map(|i| (text[i], i))
        .unzip()
}

struct Part<'a> {
    text: &'a [u16],
    start: usize,
}

impl Part<'_> {
    fn range(&self) -> Range<usize> {
        self.start..self.start + self.text.len()
    }
}

fn shared(a: &[u16], b: &[u16], reverse: bool) -> usize {
    let n = if reverse {
        a.iter()
            .rev()
            .zip(b.iter().rev())
            .take_while(|(x, y)| x == y)
            .count()
    } else {
        a.iter().zip(b).take_while(|(x, y)| x == y).count()
    };
    let cut = if reverse { a.len() - n } else { n };
    n - usize::from(n > 0 && a.get(cut).is_some_and(|u| (0xdc00..=0xdfff).contains(u)))
}

/// Patience diff. Use words unique to both sides of the current gap.
/// Without a unique word, repeated copies are paired in reading order.
fn anchors(old: &[Part<'_>], new: &[Part<'_>], subwords: bool) -> Vec<(usize, usize)> {
    // Link equal words in source order. Remember the first match
    // so a second occurrence in either text cancels its uniqueness.
    let mut index = HashMap::with_capacity(old.len() / 2);
    let mut next = vec![old.len(); old.len()];
    for (i, part) in old.iter().enumerate().rev() {
        if matches!(part.text, [9 | MARK | 32]) {
            continue;
        }
        let entry = index.entry(part.text).or_insert((old.len(), old.len()));
        next[i] = entry.0;
        entry.0 = i;
    }
    let mut pairs = Vec::new();
    let mut unique = vec![false; old.len()];
    for (j, part) in new.iter().enumerate() {
        if matches!(part.text, [9 | MARK | 32]) {
            continue;
        }
        if let Some((at, seen)) = index.get_mut(part.text) {
            if *seen != old.len() {
                unique[*seen] = false;
            }
            if *at < old.len() {
                let i = *at;
                *at = next[i];
                unique[i] = *at == old.len() && *seen == old.len();
                *seen = i;
                pairs.push((i, j));
            }
        }
    }
    if subwords && old.iter().all(|w| w.text[0] < 128) {
        // Single shared letters inside different words are not anchors.
        pairs.retain(|&(i, _)| unique[i] && old[i].text.len() > 1);
    } else if unique.contains(&true) {
        pairs.retain(|&(i, _)| unique[i]);
    }
    if pairs.windows(2).all(|p| p[0].0 < p[1].0) {
        return pairs;
    }
    // The end of the best increasing chain of each length, and the
    // preceding pair of each chosen word.
    let mut tails: Vec<usize> = Vec::new();
    let mut prev = vec![0; pairs.len()];
    for (k, &(i, _)) in pairs.iter().enumerate() {
        let n = tails.partition_point(|&t| pairs[t].0 < i);
        if n > 0 {
            prev[k] = tails[n - 1];
        }
        if n == tails.len() {
            tails.push(k);
        } else {
            tails[n] = k;
        }
    }
    let mut k = *tails.last().unwrap();
    for t in tails.iter_mut().rev() {
        *t = k;
        k = prev[k];
    }
    tails.into_iter().map(|t| pairs[t]).collect()
}

/// Keep letters and digits together. Delimiters and symbols are complete
/// Unicode scalars, so two emoji cannot share just a leading surrogate.
fn tokens(input: &[u16], range: Range<usize>, subwords: bool) -> Vec<Part<'_>> {
    let text = &input[range.clone()];
    let mut words = Vec::new();
    if subwords && text.iter().all(|&c| c < 128) {
        let mut start = range.start;
        for text in text.chunk_by(|x, y| x == y) {
            words.push(Part { start, text });
            start += text.len();
        }
        return words;
    }
    let (mut start, mut at) = (0, 0);
    for c in char::decode_utf16(text.iter().copied()) {
        let c = c.unwrap_or(char::REPLACEMENT_CHARACTER);
        let end = at + c.len_utf16();
        if !c.is_alphanumeric() || (subwords && !c.is_ascii()) {
            if start < at {
                words.push(Part {
                    start: range.start + start,
                    text: &text[start..at],
                });
            }
            words.push(Part {
                start: range.start + at,
                text: &text[at..end],
            });
            start = end;
        }
        at = end;
    }
    if start < at {
        words.push(Part {
            start: range.start + start,
            text: &text[start..],
        });
    }
    words
}
