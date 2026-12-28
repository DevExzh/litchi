//! Pair identical paragraphs in occurrence order, then score the
//! remaining candidates by the length of their common word multiset.
use super::{MARK, myers::work};
use std::{
    collections::{BTreeSet, HashMap},
    ops::Range,
};

const COMMON: usize = 8;

fn cjk(c: char) -> bool {
    matches!(c as u32, 0x3040..=0x30ff|0x3400..=0x4dbf|0x4e00..=0x9fff|0xac00..=0xd7af|0xf900..=0xfaff|0x20000..=0x323af)
}

/// A word, one CJK character, or a single separator. Interning keeps
/// comparisons in the edit frontier independent of word length.
pub(super) fn tokens<'a>(
    s: &'a [u16],
    index: &mut HashMap<&'a [u16], u32>,
) -> (Vec<u32>, Vec<usize>) {
    work(s.len());
    let mut ends = vec![0];
    let mut at = 0;
    for c in char::decode_utf16(s.iter().copied()) {
        let c = c.unwrap_or(char::REPLACEMENT_CHARACTER);
        let end = at + c.len_utf16();
        if !c.is_alphanumeric() || cjk(c) {
            if ends.last() != Some(&at) {
                ends.push(at);
            }
            ends.push(end);
        }
        at = end;
    }
    if ends.last() != Some(&at) {
        ends.push(at);
    }
    let keys = ends
        .windows(2)
        .map(|w| {
            let next = index.len() as u32;
            *index.entry(&s[w[0]..w[1]]).or_insert(next)
        })
        .collect();
    (keys, ends)
}

#[derive(Default)]
struct Words {
    lengths: HashMap<u32, usize>,
    total: usize,
}

impl Words {
    fn score(&self, other: &Self) -> usize {
        let (short, long) = if self.lengths.len() < other.lengths.len() {
            (self, other)
        } else {
            (other, self)
        };
        work(short.lengths.len());
        short
            .lengths
            .iter()
            .map(|(key, &n)| n.min(long.lengths.get(key).copied().unwrap_or(0)))
            .sum()
    }
}

fn similar<'a>(
    old: &'a [u16],
    new: &'a [u16],
    before: &[Range<usize>],
    after: &[Range<usize>],
    paired: &mut [Option<usize>],
    used: &mut [bool],
) {
    let mut index = HashMap::new();
    let mut words = |text: &'a [u16]| {
        let mut words = Words::default();
        let (ids, ends) = tokens(text, &mut index);
        for (key, part) in ids.into_iter().zip(ends.windows(2)) {
            let s = &text[part[0]..part[1]];
            if let Some(Ok(c)) = char::decode_utf16(s.iter().copied()).next()
                && c.is_alphanumeric()
            {
                *words.lengths.entry(key).or_default() += s.len();
                words.total += s.len();
            }
        }
        words
    };
    let left: Vec<_> = before
        .iter()
        .zip(&*paired)
        .map(|(p, m)| m.is_none().then(|| words(&old[p.clone()])))
        .collect();
    let right: Vec<_> = after
        .iter()
        .zip(&*used)
        .map(|(p, m)| (!m).then(|| words(&new[p.clone()])))
        .collect();
    // Cap posting lists before comparing paragraphs. Count each word
    // once per remaining paragraph, including on the source side.
    let mut freq = vec![0; index.len()];
    for w in left.iter().chain(&right).flatten() {
        for &key in w.lengths.keys() {
            freq[key as usize] += 1;
        }
    }
    let mut postings = vec![Vec::new(); index.len()];
    for (j, words) in right.iter().enumerate() {
        if let Some(w) = words {
            for &key in w.lengths.keys() {
                if freq[key as usize] <= COMMON {
                    postings[key as usize].push(j);
                }
            }
        }
    }
    let mut seen = vec![usize::MAX; after.len()];
    for (i, source) in left.iter().enumerate() {
        let Some(source) = source else { continue };
        let mut best = None;
        for &key in source.lengths.keys() {
            for &j in &postings[key as usize] {
                work(1);
                if used[j] || seen[j] == i {
                    continue;
                }
                seen[j] = i;
                let dest = right[j].as_ref().unwrap();
                let score = source.score(dest);
                if 2 * score >= source.total.min(dest.total)
                    && best.is_none_or(|(s, k)| score > s || (score == s && j < k))
                {
                    best = Some((score, j));
                }
            }
        }
        if let Some((_, j)) = best {
            paired[i] = Some(j);
            used[j] = true;
        }
    }
}

fn lines(text: &[u16]) -> Vec<Range<usize>> {
    let mut start = 0;
    text.split_inclusive(|&c| c == MARK)
        .map(|line| {
            let at = start;
            start += line.len();
            at..start
        })
        .collect()
}

pub(super) fn paragraphs(old: &[u16], new: &[u16]) -> Vec<(Range<usize>, Range<usize>)> {
    work(old.len() + new.len());
    let (before, after) = (lines(old), lines(new));
    let mut paired = vec![None; before.len()];
    let mut used = vec![false; after.len()];
    let mut first = HashMap::new();
    let mut next = vec![None; after.len()];
    for (j, p) in after.iter().enumerate().rev() {
        next[j] = first.insert(&new[p.clone()], j);
    }
    for (i, p) in before.iter().enumerate() {
        if let Some(j) = first.remove(&old[p.clone()]) {
            paired[i] = Some(j);
            used[j] = true;
            if let Some(k) = next[j] {
                first.insert(&new[after[k].clone()], k);
            }
        }
    }
    if paired.contains(&None) && used.contains(&false) {
        similar(old, new, &before, &after, &mut paired, &mut used);
    }
    // Unpaired lines can inherit a replacement only inside the gap
    // delimited by their already paired neighbours.
    let mut free: BTreeSet<_> = (0..used.len()).filter(|&j| !used[j]).collect();
    let mut left = 0;
    let mut start = 0;
    for i in 0..=before.len() {
        let Some(j) = paired.get(i).copied().unwrap_or(Some(after.len())) else {
            continue;
        };
        let gap = if left <= j { left..j } else { j + 1..left - 1 };
        for entry in &mut paired[start..i] {
            let Some(&k) = free.range(gap.clone()).next() else {
                break;
            };
            *entry = Some(k);
            free.remove(&k);
        }
        start = i + 1;
        left = j + 1;
    }
    before
        .into_iter()
        .zip(paired)
        .filter_map(|(p, q)| q.map(|j| (p, after[j].clone())))
        .collect()
}
