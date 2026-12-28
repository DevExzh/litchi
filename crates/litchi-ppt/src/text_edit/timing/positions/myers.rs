//! Shortest insertion/deletion script for a pair of token sequences.
//! Each diagonal carries its path as one bit per edit. The fixed distance
//! limit lets us keep one frontier without saving a trace of previous rows.

use std::ops::Range;
pub(super) const LIMIT: usize = 256;
pub(super) type Gap = (Range<usize>, Range<usize>);

#[cfg(test)]
thread_local! {pub(super) static WORK:std::cell::Cell<usize>=const {std::cell::Cell::new(0)};}

#[inline]
pub(super) fn work(_n: usize) {
    #[cfg(test)]
    WORK.with(|w| w.set(w.get() + _n));
}

#[derive(Clone, Copy, Default)]
struct Path {
    x: usize,
    deletions: [u64; LIMIT / 64],
}

pub(super) fn diff(old: &[u32], new: &[u32]) -> Option<Vec<Gap>> {
    if old.len().abs_diff(new.len()) > LIMIT {
        return None;
    }
    let limit = LIMIT.min(old.len() + new.len());
    let mut row = vec![Path::default(); limit + 1];
    for d in 0..=limit {
        // i deletions and d-i insertions. Descending order keeps the
        // two possible predecessors available until we use them.
        for i in (0..=d).rev() {
            work(1);
            if i > 0 && (i == d || row[i - 1].x >= row[i].x) {
                row[i] = row[i - 1];
                row[i].x += 1;
                row[i].deletions[(d - 1) / 64] |= 1 << ((d - 1) % 64);
            }
            let path = &mut row[i];
            let mut y = path.x + d - 2 * i;
            while path.x < old.len() && y < new.len() && old[path.x] == new[y] {
                work(1);
                path.x += 1;
                y += 1;
            }
            if path.x == old.len() && y == new.len() {
                let mut gaps = Vec::<Gap>::new();
                let (mut x, mut y) = (0, 0);
                for step in 0..d {
                    while x < old.len() && y < new.len() && old[x] == new[y] {
                        work(1);
                        x += 1;
                        y += 1;
                    }
                    let (a, b) = (x, y);
                    if path.deletions[step / 64] & (1 << (step % 64)) != 0 {
                        x += 1;
                    } else {
                        y += 1;
                    }
                    if let Some((left, right)) = gaps.last_mut()
                        && left.end == a
                    {
                        left.end = x;
                        right.end = y;
                    } else {
                        gaps.push((a..x, b..y));
                    }
                }
                return Some(gaps);
            }
        }
    }
    None
}

/// Convert the character script back to native UTF-16 positions. Never
/// split a surrogate pair, even if two emoji share their first unit.
pub(super) fn characters(old: &[u16], new: &[u16]) -> Option<Vec<Gap>> {
    fn decode(text: &[u16]) -> (Vec<u32>, Vec<usize>) {
        let mut keys = Vec::with_capacity(text.len());
        let mut ends = Vec::with_capacity(text.len() + 1);
        let mut at = 0;
        ends.push(0);
        for c in char::decode_utf16(text.iter().copied()) {
            at += c.as_ref().map_or(1, |c| c.len_utf16());
            keys.push(c.map_or_else(|e| u32::from(e.unpaired_surrogate()), u32::from));
            ends.push(at);
        }
        (keys, ends)
    }
    work(old.len() + new.len());
    let (a, x) = decode(old);
    let (b, y) = decode(new);
    let mut gaps = diff(&a, &b)?;
    for (l, r) in &mut gaps {
        *l = x[l.start]..x[l.end];
        *r = y[r.start]..y[r.end];
    }
    Some(gaps)
}

pub(super) fn middle(old: &[u16], new: &[u16]) -> Gap {
    let mut head = old.iter().zip(new).take_while(|(a, b)| a == b).count();
    let low = |s: &[u16], i| s.get(i).is_some_and(|u| (0xdc00..=0xdfff).contains(u));
    if head > 0 && (low(old, head) || low(new, head)) {
        head -= 1;
    }
    let mut tail = old[head..]
        .iter()
        .rev()
        .zip(new[head..].iter().rev())
        .take_while(|(a, b)| a == b)
        .count();
    if tail > 0 && low(old, old.len() - tail) {
        tail -= 1;
    }
    work(head + tail + 2);
    (head..old.len() - tail, head..new.len() - tail)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn scripts_are_shortest_and_copy_only_equal_text() {
        // All binary words up to five characters, against the simple
        // insert/delete distance recurrence.
        let words: Vec<Vec<u32>> = (1u32..64)
            .map(|x| (0..x.ilog2()).map(|s| (x >> s) & 1).collect())
            .collect();
        for a in &words {
            for b in &words {
                let mut row: Vec<_> = (0..=b.len()).collect();
                for u in a {
                    let mut diagonal = row[0];
                    row[0] += 1;
                    for (j, v) in b.iter().enumerate() {
                        let cost = if u == v {
                            diagonal
                        } else {
                            1 + row[j].min(row[j + 1])
                        };
                        diagonal = std::mem::replace(&mut row[j + 1], cost);
                    }
                }
                let (mut i, mut j, mut d) = (0, 0, 0);
                for (x, y) in diff(a, b).unwrap() {
                    assert_eq!(a[i..x.start], b[j..y.start]);
                    d += x.len() + y.len();
                    (i, j) = (x.end, y.end);
                }
                assert_eq!(a[i..], b[j..]);
                assert_eq!(d, row[b.len()]);
            }
        }
        assert!(diff(&[0; 128], &[1; 128]).is_some());
        assert!(diff(&[0; 128], &[1; 129]).is_none());
    }
}
