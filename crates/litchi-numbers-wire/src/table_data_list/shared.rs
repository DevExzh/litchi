//! Lists reference their physical segments directly. Neither validation
//! nor lookup builds an index of the interleaved keys.

use super::{AllocationTarget, CoordinatorIssue, ListDecoder, ListReadPolicy, Message};
use std::cmp::Reverse;
use std::collections::{BinaryHeap, HashMap, HashSet};
use std::sync::Arc;

type Block<T> = Arc<[(u32, T)]>;
#[derive(Clone, Debug, Eq, Hash, PartialEq)]
enum Checked {
    Pair(i32, u64, u64),
    Set(i32, Arc<[u64]>),
}
const INLINE: usize = 8;

/// Immutable segments from one source, separated by list role.
#[derive(Debug)]
pub struct SegmentCache<T> {
    values: HashMap<(i32, u64), Block<T>>,
    pending: Vec<(i32, u64)>,
    // Only the verdict of a nontrivial intersection check. A private
    // segment in another root cannot invalidate the shared pair's proof.
    disjoint: HashSet<Checked>,
    pending_checks: Vec<Checked>,
    scanned: usize,
}

impl<T> Default for SegmentCache<T> {
    fn default() -> Self {
        Self {
            values: HashMap::new(),
            pending: Vec::new(),
            disjoint: HashSet::new(),
            pending_checks: Vec::new(),
            scanned: 0,
        }
    }
}

impl<T> SegmentCache<T> {
    /// Roll back unpublished physical entries and proofs together. Work
    /// spent inspecting a rejected candidate is never refunded.
    pub fn finish_table(&mut self, committed: bool) {
        if committed {
            self.pending.clear();
            self.pending_checks.clear();
        } else {
            for pair in self.pending_checks.drain(..) {
                self.disjoint.remove(&pair);
            }
            for key in self.pending.drain(..) {
                self.values.remove(&key);
            }
        }
    }

    fn charge_scan(&mut self, amount: usize) -> Result<(), CoordinatorIssue> {
        let maximum = litchi_iwa_common::WireLimits::MAX_FIELDS;
        let observed = self.scanned.saturating_add(amount);
        if observed > maximum {
            return Err(CoordinatorIssue::EntryLimit { observed, maximum });
        }
        self.scanned = observed;
        Ok(())
    }

    fn check_pair(
        &mut self,
        role: i32,
        left: (Option<u64>, &Block<T>),
        right: (Option<u64>, &Block<T>),
    ) -> Result<(), CoordinatorIssue> {
        let (_, a) = left;
        let (_, b) = right;
        if a.is_empty() || b.is_empty() || a[0].0 > b[b.len() - 1].0 || b[0].0 > a[a.len() - 1].0 {
            return Ok(());
        }
        // Seek past gaps instead of scanning a large shared segment for
        // each private key. Tiny checks need no retained verdict.
        let (small, large) = if a.len() <= b.len() { (a, b) } else { (b, a) };
        let pair = left
            .0
            .zip(right.0)
            .filter(|_| small.len() > INLINE)
            .map(|(l, r)| Checked::Pair(role, l.min(r), l.max(r)));
        if pair.as_ref().is_some_and(|key| self.disjoint.contains(key)) {
            return Ok(());
        }
        if small.len() > INLINE {
            self.charge_scan(small.len())?;
        }
        if small.len() <= INLINE || small.len() < large.len() / 8 {
            for &(key, _) in small.iter() {
                if large.binary_search_by_key(&key, |e| e.0).is_ok() {
                    return Err(CoordinatorIssue::DuplicateEntryKey { key });
                }
            }
        } else {
            let mut other = large.as_ref();
            for &(key, _) in small.iter() {
                while let Some((first, rest)) = other.split_first() {
                    if first.0 >= key {
                        if first.0 == key {
                            return Err(CoordinatorIssue::DuplicateEntryKey { key });
                        }
                        break;
                    }
                    other = rest;
                }
            }
        }
        self.remember_check(pair)
    }

    fn remember_check(&mut self, proof: Option<Checked>) -> Result<(), CoordinatorIssue> {
        if let Some(key) = proof {
            self.disjoint.try_reserve(1).map_err(|_| allocation(1))?;
            self.pending_checks
                .try_reserve(1)
                .map_err(|_| allocation(1))?;
            self.disjoint.insert(key.clone());
            self.pending_checks.push(key);
        }
        Ok(())
    }
}

/// Sorted entries from one root and its referenced physical segments.
#[derive(Debug)]
pub struct Entries<T>(Layout<T>);

#[derive(Debug)]
enum Layout<T> {
    Flat(Block<T>),
    Segmented(Arc<[Block<T>]>),
}

impl<T> Clone for Entries<T> {
    fn clone(&self) -> Self {
        Self(match &self.0 {
            Layout::Flat(v) => Layout::Flat(Arc::clone(v)),
            Layout::Segmented(v) => Layout::Segmented(Arc::clone(v)),
        })
    }
}

impl<T: PartialEq> PartialEq for Entries<T> {
    fn eq(&self, other: &Self) -> bool {
        self.len() == other.len() && self.iter().eq(other.iter())
    }
}
impl<T: Eq> Eq for Entries<T> {}

impl<T> Default for Entries<T> {
    fn default() -> Self {
        Self(Layout::Flat(Arc::default()))
    }
}

impl<T> From<Vec<(u32, T)>> for Entries<T> {
    fn from(values: Vec<(u32, T)>) -> Self {
        Self(Layout::Flat(values.into()))
    }
}

impl<T> Entries<T> {
    fn blocks(&self) -> &[Block<T>] {
        match &self.0 {
            Layout::Flat(v) => std::slice::from_ref(v),
            Layout::Segmented(v) => v,
        }
    }
    /// Total logical entries across the root and its segments.
    #[must_use]
    pub fn len(&self) -> usize {
        self.blocks().iter().map(|b| b.len()).sum()
    }
    /// Whether the logical list has no entries.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.blocks().iter().all(|b| b.is_empty())
    }
    /// Look up a cell key without materializing any intervening entry.
    pub fn get(&self, key: u32) -> Option<&T> {
        self.blocks().iter().find_map(|b| {
            if key < b.first()?.0 || key > b.last()?.0 {
                return None;
            }
            b.binary_search_by_key(&key, |e| e.0).ok().map(|i| &b[i].1)
        })
    }
    /// Merge the segment heads in increasing key order without allocating.
    pub fn iter(&self) -> impl ExactSizeIterator<Item = &(u32, T)> {
        Ordered {
            blocks: self.blocks(),
            cursors: [0; INLINE],
            first: 0,
            last: None,
            remaining: self.len(),
        }
    }
}

struct Ordered<'a, T> {
    blocks: &'a [Block<T>],
    cursors: [usize; INLINE],
    first: usize,
    last: Option<u32>,
    remaining: usize,
}

impl<'a, T> Iterator for Ordered<'a, T> {
    type Item = &'a (u32, T);

    fn size_hint(&self) -> (usize, Option<usize>) {
        (self.remaining, Some(self.remaining))
    }

    fn next(&mut self) -> Option<Self::Item> {
        if self.remaining == 0 {
            return None;
        }
        let blocks = self.blocks;
        let mut best: Option<(usize, &(u32, T))> = None;
        for (i, block) in blocks.iter().enumerate().skip(self.first) {
            // Wide lists are sorted by their first key. Skip exhausted
            // ranges and stop at ranges that cannot contain the next key.
            if blocks.len() > INLINE && best.is_some_and(|(_, e)| block[0].0 > e.0) {
                break;
            }
            let pos = self.cursors.get(i).copied().unwrap_or_else(|| {
                self.last
                    .map_or(0, |key| block.partition_point(|e| e.0 <= key))
            });
            if let Some(entry) = block.get(pos) {
                if best.is_none_or(|(_, e)| entry.0 < e.0) {
                    best = Some((i, entry));
                }
            } else if i == self.first {
                self.first += 1;
            }
        }
        let (slot, entry) = best?;
        if let Some(cursor) = self.cursors.get_mut(slot) {
            *cursor += 1;
        }
        self.last = Some(entry.0);
        self.remaining -= 1;
        Some(entry)
    }
}

impl<T> ExactSizeIterator for Ordered<'_, T> {}

impl<T> std::ops::Index<usize> for Entries<T> {
    type Output = (u32, T);
    fn index(&self, index: usize) -> &Self::Output {
        match &self.0 {
            Layout::Flat(v) => &v[index],
            Layout::Segmented(_) => self.iter().nth(index).expect("list index out of bounds"),
        }
    }
}

fn allocation(amount: usize) -> CoordinatorIssue {
    CoordinatorIssue::Allocation {
        target: AllocationTarget::Values,
        amount,
    }
}

pub(super) struct Selection<'a, T> {
    cache: &'a mut SegmentCache<T>,
    blocks: Vec<Block<T>>,
}

impl<T> Selection<'_, T> {
    pub(super) fn reuse(&mut self, key: (i32, u64)) -> Result<bool, CoordinatorIssue> {
        let Some(entries) = self.cache.values.get(&key) else {
            return Ok(false);
        };
        self.blocks.try_reserve(1).map_err(|_| allocation(1))?;
        self.blocks.push(Arc::clone(entries));
        Ok(true)
    }
    #[cfg(test)]
    fn remember(
        &mut self,
        key: (i32, u64),
        entries: Vec<(u32, T)>,
    ) -> Result<(), CoordinatorIssue> {
        self.append(Some(key), entries)
    }

    pub(super) fn append(
        &mut self,
        key: Option<(i32, u64)>,
        mut entries: Vec<(u32, T)>,
    ) -> Result<(), CoordinatorIssue> {
        entries.sort_unstable_by_key(|e| e.0);
        if let Some(pair) = entries.windows(2).find(|p| p[0].0 == p[1].0) {
            return Err(CoordinatorIssue::DuplicateEntryKey { key: pair[0].0 });
        }
        self.blocks.try_reserve(1).map_err(|_| allocation(1))?;
        let entries: Block<T> = entries.into();
        if let Some(key) = key {
            self.cache
                .values
                .try_reserve(1)
                .map_err(|_| allocation(1))?;
            self.cache
                .pending
                .try_reserve(1)
                .map_err(|_| allocation(1))?;
            self.cache.values.insert(key, Arc::clone(&entries));
            self.cache.pending.push(key);
        }
        self.blocks.push(entries);
        Ok(())
    }

    pub(super) fn validate(
        &mut self,
        role: i32,
        ids: &[u64],
        local: &mut Vec<(u32, T)>,
        maximum: usize,
    ) -> Result<(), CoordinatorIssue> {
        let observed = self
            .blocks
            .iter()
            .fold(local.len(), |n, b| n.saturating_add(b.len()));
        if observed > maximum {
            return Err(CoordinatorIssue::EntryLimit { observed, maximum });
        }
        if self.blocks.is_empty() {
            return Ok(());
        }
        if !local.is_empty() {
            self.blocks.try_reserve(1).map_err(|_| allocation(1))?;
            self.blocks.push(std::mem::take(local).into());
        }
        if self.blocks.len() <= INLINE {
            for (i, block) in self.blocks.iter().enumerate() {
                for (j, other) in self.blocks[..i].iter().enumerate() {
                    self.cache.check_pair(
                        role,
                        (ids.get(i).copied(), block),
                        (ids.get(j).copied(), other),
                    )?;
                }
            }
        } else {
            self.check_wide(role, ids)?;
            self.blocks.retain(|b| !b.is_empty());
            self.blocks.sort_unstable_by_key(|b| b[0].0);
        }
        Ok(())
    }

    // A wide list uses one temporary cursor per segment. Check a few
    // private additions separately so changing their IDs never requires
    // another merge of all shared entries. No cursor survives validation.
    fn check_wide(&mut self, role: i32, ids: &[u64]) -> Result<(), CoordinatorIssue> {
        let separate = self.blocks.iter().filter(|b| b.len() <= INLINE).count() <= INLINE;
        let mut identity = Vec::new();
        let mut heads = BinaryHeap::new();
        let mut entries = 0usize;
        let mut memoize = true;
        let count = self.blocks.len();
        identity
            .try_reserve_exact(count)
            .map_err(|_| allocation(count))?;
        heads.try_reserve(count).map_err(|_| allocation(count))?;
        for (i, block) in self.blocks.iter().enumerate() {
            let Some(first) = block.first() else {
                continue;
            };
            if separate && block.len() <= INLINE {
                for (j, other) in self.blocks.iter().enumerate() {
                    if j < i || other.len() > INLINE {
                        self.cache.check_pair(role, (None, block), (None, other))?;
                    }
                }
                continue;
            }
            if let Some(&id) = ids.get(i) {
                identity.push(id);
            } else {
                memoize = false;
            }
            entries += block.len();
            heads.push(Reverse((first.0, i, 0usize)));
        }
        if heads.len() < 2 {
            return Ok(());
        }
        let proof = (memoize && entries > count.saturating_mul(INLINE)).then(|| {
            identity.sort_unstable();
            Checked::Set(role, identity.into())
        });
        if proof
            .as_ref()
            .is_some_and(|key| self.cache.disjoint.contains(key))
        {
            return Ok(());
        }
        let mut previous = None;
        while let Some(Reverse((key, slot, pos))) = heads.pop() {
            if previous == Some(key) {
                return Err(CoordinatorIssue::DuplicateEntryKey { key });
            }
            let block = &self.blocks[slot];
            let end = match heads.peek() {
                Some(Reverse((next, _, _))) if key == *next => {
                    return Err(CoordinatorIssue::DuplicateEntryKey { key });
                },
                Some(Reverse((next, _, _))) => pos + block[pos..].partition_point(|e| e.0 < *next),
                None => block.len(),
            };
            previous = Some(block[end - 1].0);
            if end < block.len() {
                self.cache.charge_scan(1)?;
                heads.push(Reverse((block[end].0, slot, end)));
            }
        }
        self.cache.remember_check(proof)
    }

    fn finish(mut self, root: Vec<(u32, T)>) -> Entries<T> {
        match self.blocks.len() {
            0 => root.into(),
            1 => Entries(Layout::Flat(self.blocks.pop().expect("one segment"))),
            _ => Entries(Layout::Segmented(self.blocks.into())),
        }
    }
}

/// Read one root against the segment cache of the same immutable package.
/// Range and duplicate checks remain local to the root that selects them.
pub fn read_list<'source, Root, Segments, Resolve, Decoder>(
    object_id: u64,
    expected_type: i32,
    root_messages: Root,
    resolve_segment: Resolve,
    decoder: &mut Decoder,
    policy: ListReadPolicy,
    cache: &mut SegmentCache<Decoder::Value>,
) -> Result<Entries<Decoder::Value>, Decoder::Error>
where
    Root: IntoIterator<Item = Message<'source>>,
    Segments: IntoIterator<Item = Message<'source>>,
    Resolve: FnMut(u64, &mut Decoder) -> Result<Option<Segments>, Decoder::Error>,
    Decoder: ListDecoder<'source>,
{
    let mut selection = Selection {
        cache,
        blocks: Vec::new(),
    };
    let root = super::read_into(
        object_id,
        expected_type,
        root_messages,
        resolve_segment,
        decoder,
        policy,
        Some(&mut selection),
    )?;
    Ok(selection.finish(root))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn select(
        cache: &mut SegmentCache<u32>,
        ids: &[u64],
        mut local: Vec<(u32, u32)>,
        max: usize,
    ) -> Result<Entries<u32>, CoordinatorIssue> {
        let mut selection = Selection {
            cache,
            blocks: Vec::new(),
        };
        for &id in ids {
            assert!(selection.reuse((2, id))?);
        }
        selection.validate(2, ids, &mut local, max)?;
        Ok(selection.finish(local))
    }

    fn remember(cache: &mut SegmentCache<u32>, id: u64, keys: impl Iterator<Item = u32>) {
        Selection {
            cache,
            blocks: Vec::new(),
        }
        .remember((2, id), keys.map(|key| (key, key)).collect())
        .unwrap();
    }

    #[test]
    fn shared_pairs_keep_private_segments_and_root_keys_independent() {
        for n in [64u32, 256, 1024] {
            for interleaved in [false, true] {
                let mut cache = SegmentCache::default();
                for id in 1..=2 {
                    remember(
                        &mut cache,
                        id,
                        (1..=n)
                            .filter(|&key| {
                                let right = if interleaved {
                                    key % 2 == 0
                                } else {
                                    key > n / 2
                                };
                                right == (id == 2)
                            })
                            .map(|k| 2 * k),
                    );
                }
                cache.finish_table(true);
                for owner in 0..n {
                    let id = u64::from(owner) + 3;
                    let private = 2 * owner + 1;
                    remember(&mut cache, id, std::iter::once(private));
                    let ids = if owner % 2 == 0 {
                        [1, 2, id]
                    } else {
                        [id, 2, 1]
                    };
                    let list = select(&mut cache, &ids, vec![(0, owner)], n as usize + 2).unwrap();
                    assert_eq!(list.get(0), Some(&owner));
                    assert_eq!(list.get(private), Some(&private));
                    assert_eq!(list.get(n * 2), Some(&(2 * n)));
                    assert_eq!(list.get(private + 2), None);
                    assert_eq!(list.len(), n as usize + 2);
                    assert_eq!(list.blocks().len(), 4);
                    if owner == n - 1 {
                        assert_eq!(list[owner as usize + 1], (private, private));
                        assert!(list.iter().is_sorted_by_key(|e| e.0));
                    }
                    cache.finish_table(true);
                }
                assert_eq!(cache.scanned, if interleaved { n as usize / 2 } else { 0 });
                assert_eq!(cache.disjoint.len(), usize::from(interleaved));
                assert_eq!(cache.values.len(), n as usize + 2);
                assert!(matches!(
                    select(&mut cache, &[1, 2], vec![(2, 99)], usize::MAX),
                    Err(CoordinatorIssue::DuplicateEntryKey { key: 2 })
                ));
                assert!(matches!(
                    select(&mut cache, &[1, 2], vec![], n as usize - 1),
                    Err(CoordinatorIssue::EntryLimit { .. })
                ));
                remember(&mut cache, 5000, std::iter::once(2));
                assert!(matches!(
                    select(&mut cache, &[1, 5000, 2], vec![], usize::MAX),
                    Err(CoordinatorIssue::DuplicateEntryKey { key: 2 })
                ));
            }
        }
    }

    #[test]
    fn rolled_back_segments_do_not_leave_a_stale_verdict() {
        let mut cache = SegmentCache::default();
        remember(&mut cache, 1, (0..32).step_by(2));
        cache.finish_table(true);
        remember(&mut cache, 2, (1..32).step_by(2));
        let list = select(&mut cache, &[1, 2], vec![], 32).unwrap();
        assert_eq!(
            list,
            Entries::from((0..32).map(|k| (k, k)).collect::<Vec<_>>())
        );
        cache.finish_table(false);
        assert!(cache.disjoint.is_empty());
        assert_eq!(cache.values.len(), 1);
        remember(&mut cache, 2, 1..17);
        assert!(matches!(
            select(&mut cache, &[2, 1], vec![], 32),
            Err(CoordinatorIssue::DuplicateEntryKey { key: 2 })
        ));
        cache.scanned = litchi_iwa_common::WireLimits::MAX_FIELDS;
        assert!(matches!(
            select(&mut cache, &[1, 2], vec![], 32),
            Err(CoordinatorIssue::EntryLimit { .. })
        ));
    }

    #[test]
    fn wide_segment_sets_merge_in_order_and_check_all_keys() {
        let mut cache = SegmentCache::default();
        let ids = (1..=16).rev().collect::<Vec<_>>();
        for &id in &ids {
            remember(&mut cache, id, (id as u32..=128).step_by(16));
        }
        let list = select(&mut cache, &ids, vec![], 128).unwrap();
        assert!(list.iter().map(|e| e.0).eq(1..=128));
        assert_eq!(list.iter().nth(73), Some(&(74, 74)));
        assert!(matches!(
            select(&mut cache, &ids, vec![(117, 0)], 129),
            Err(CoordinatorIssue::DuplicateEntryKey { key: 117 })
        ));
    }
}

#[cfg(test)]
mod wide_tests {
    use super::*;

    #[test]
    fn a_private_key_does_not_repeat_a_wide_merge() {
        let mut cache = SegmentCache::default();
        let ids = (1u64..=12).collect::<Vec<_>>();
        for owner in 0..1024 {
            let mut selected = Selection {
                cache: &mut cache,
                blocks: vec![],
            };
            for &id in &ids {
                if !selected.reuse((1, id)).unwrap() {
                    selected
                        .remember(
                            (1, id),
                            (id as u32..=1200).step_by(12).map(|k| (k, k)).collect(),
                        )
                        .unwrap();
                }
            }
            let mut local = vec![(0, owner)];
            selected.validate(1, &ids, &mut local, 1201).unwrap();
            let list = selected.finish(local);
            assert_eq!(list.get(0), Some(&owner));
            cache.finish_table(true);
        }
        assert_eq!(cache.disjoint.len(), 1);
        assert!(cache.scanned < 1200);
    }
}
