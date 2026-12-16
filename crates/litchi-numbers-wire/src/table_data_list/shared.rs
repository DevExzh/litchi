//! Immutable, source-scoped backing for segmented data lists.
//! The ordinary coordinator still proves each root and each physical
//! segment. Publishing a list links ranges instead of copying their values.

use super::{AllocationTarget, CoordinatorIssue, ListDecoder, ListReadPolicy, Message};
use std::cmp::Reverse;
use std::collections::{BinaryHeap, HashMap};
use std::sync::Arc;

type Block<T> = Arc<[(u32, T)]>;
type Groups<T> = HashMap<Arc<[u64]>, Entries<T>>;
type GroupKey = (i32, Arc<[u64]>);

/// One immutable package's validated segments, separated by list role.
#[derive(Debug)]
pub struct SegmentCache<T> {
    values: HashMap<(i32, u64), Block<T>>,
    pending: Vec<(i32, u64)>,
    splits: usize,
    groups: HashMap<i32, Groups<T>>,
    pending_groups: Vec<GroupKey>,
}

impl<T> Default for SegmentCache<T> {
    fn default() -> Self {
        Self {
            values: HashMap::new(),
            pending: Vec::new(),
            splits: 0,
            groups: HashMap::new(),
            pending_groups: Vec::new(),
        }
    }
}

impl<T> SegmentCache<T> {
    fn charge_splits(&mut self, amount: usize) -> Result<(), CoordinatorIssue> {
        let maximum = litchi_iwa_common::WireLimits::MAX_FIELDS;
        let observed = self.splits.saturating_add(amount);
        if observed > maximum {
            return Err(CoordinatorIssue::EntryLimit { observed, maximum });
        }
        self.splits = observed;
        Ok(())
    }

    /// Commit or discard entries staged since the previous table boundary.
    pub fn finish_table(&mut self, committed: bool) {
        if !committed {
            for (role, ids) in self.pending_groups.drain(..) {
                if let Some(groups) = self.groups.get_mut(&role) {
                    groups.remove(&ids);
                }
            }
            for key in self.pending.drain(..) {
                self.values.remove(&key);
            }
        } else {
            self.pending.clear();
            self.pending_groups.clear();
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct Span<T> {
    entries: Block<T>,
    start: usize,
    offset: usize,
    len: usize,
}

/// An ordered list of immutable entries. A single-segment root holds just
/// a shared pointer to its original segment. Interleaved keys use spans.
#[derive(Debug)]
pub struct Entries<T>(Layout<T>);

impl<T> Clone for Entries<T> {
    fn clone(&self) -> Self {
        Self(match &self.0 {
            Layout::Flat(block) => Layout::Flat(Arc::clone(block)),
            Layout::Spans(spans) => Layout::Spans(Arc::clone(spans)),
            Layout::Local(local) => Layout::Local(Arc::clone(local)),
        })
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum Layout<T> {
    Flat(Block<T>),
    Spans(Arc<[Span<T>]>),
    Local(Arc<Local<T>>),
}

// At most two layers: one shared two-segment index, then the optional
// root-local entries. Neither layer copies the underlying cell values.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Local<T> {
    base: Entries<T>,
    entries: Block<T>,
    ranks: Vec<usize>,
}

// Lists compare by cell value regardless of their physical segment layout.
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
    /// Total logical entries across the root and its segments.
    #[must_use]
    pub fn len(&self) -> usize {
        match &self.0 {
            Layout::Flat(v) => v.len(),
            Layout::Local(local) => local.base.len() + local.entries.len(),
            Layout::Spans(spans) => spans.last().map_or(0, |s| s.offset + s.len),
        }
    }
    /// Whether the logical list has no entries.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.len() == 0
    }
    /// Look up a cell key in validated source order.
    pub fn get(&self, key: u32) -> Option<&T> {
        let slice = match &self.0 {
            Layout::Flat(entries) => entries.as_ref(),
            Layout::Local(local) => {
                return local
                    .entries
                    .binary_search_by_key(&key, |e| e.0)
                    .map_or_else(
                        |_| local.base.get(key),
                        |index| Some(&local.entries[index].1),
                    );
            },
            Layout::Spans(spans) => {
                let span =
                    spans.get(spans.partition_point(|s| s.entries[s.start + s.len - 1].0 < key))?;
                &span.entries[span.start..span.start + span.len]
            },
        };
        let index = slice.binary_search_by_key(&key, |e| e.0).ok()?;
        Some(&slice[index].1)
    }
    /// Visit all entries in increasing key order.
    pub fn iter(&self) -> impl ExactSizeIterator<Item = &(u32, T)> {
        (0..self.len()).map(|index| &self[index])
    }
}

impl<T> std::ops::Index<usize> for Entries<T> {
    type Output = (u32, T);
    fn index(&self, index: usize) -> &Self::Output {
        match &self.0 {
            Layout::Flat(entries) => &entries[index],
            Layout::Local(local) => match local.ranks.binary_search(&index) {
                Ok(position) => &local.entries[position],
                Err(before) => &local.base[index - before],
            },
            Layout::Spans(spans) => {
                let span = &spans[spans.partition_point(|s| s.offset + s.len <= index)];
                &span.entries[span.start + (index - span.offset)]
            },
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
    key: Option<GroupKey>,
    group: Option<Entries<T>>,
}

impl<T> Selection<'_, T> {
    // Selection is package-local. Unordered references to the same
    // physical set have the same key order, regardless of the root ID.
    pub(super) fn select_group(
        &mut self,
        role: i32,
        ids: &mut [u64],
    ) -> Result<bool, CoordinatorIssue> {
        if ids.len() < 2 {
            return Ok(false);
        }
        ids.sort_unstable();
        if let Some(spans) = self
            .cache
            .groups
            .get(&role)
            .and_then(|groups| groups.get(&*ids))
        {
            self.group = Some(spans.clone());
            return Ok(true);
        }
        self.key = Some((role, Arc::from(&*ids)));
        Ok(false)
    }

    pub(super) fn reuse(&mut self, key: (i32, u64)) -> Result<bool, CoordinatorIssue> {
        let Some(entries) = self.cache.values.get(&key) else {
            return Ok(false);
        };
        self.blocks.try_reserve(1).map_err(|_| allocation(1))?;
        self.blocks.push(Arc::clone(entries));
        Ok(true)
    }
    pub(super) fn remember(
        &mut self,
        key: (i32, u64),
        mut entries: Vec<(u32, T)>,
    ) -> Result<(), CoordinatorIssue> {
        entries.sort_unstable_by_key(|e| e.0);
        if let Some(pair) = entries.windows(2).find(|p| p[0].0 == p[1].0) {
            return Err(CoordinatorIssue::DuplicateEntryKey { key: pair[0].0 });
        }
        self.cache
            .values
            .try_reserve(1)
            .map_err(|_| allocation(1))?;
        self.cache
            .pending
            .try_reserve(1)
            .map_err(|_| allocation(1))?;
        self.blocks.try_reserve(1).map_err(|_| allocation(1))?;
        let entries: Block<T> = entries.into();
        self.cache.values.insert(key, Arc::clone(&entries));
        self.cache.pending.push(key);
        self.blocks.push(entries);
        Ok(())
    }

    fn finish(
        mut self,
        root: Vec<(u32, T)>,
        maximum: usize,
    ) -> Result<Entries<T>, CoordinatorIssue> {
        let base = if let Some(group) = self.group.take() {
            group
        } else if self.blocks.is_empty() {
            return Ok(root.into());
        } else if self.blocks.len() == 1 {
            Entries(Layout::Flat(Arc::clone(&self.blocks[0])))
        } else {
            // For two interleaved blocks, store one rank per key in the
            // smaller block instead of a full span per alternating entry.
            let group = if let [a, b] = self.blocks.as_slice()
                && let (Some(first_a), Some(last_a), Some(first_b), Some(last_b)) =
                    (a.first(), a.last(), b.first(), b.last())
                && first_a.0 <= last_b.0
                && first_b.0 <= last_a.0
            {
                let (base, extra) = if a.len() >= b.len() { (a, b) } else { (b, a) };
                self.cache.charge_splits(extra.len())?;
                Self::overlay(
                    Entries(Layout::Flat(Arc::clone(base))),
                    Arc::clone(extra),
                    maximum,
                )?
            } else {
                Entries(Layout::Spans(self.merge_segments(maximum)?))
            };
            if let Some((role, ids)) = self.key.take() {
                self.cache
                    .groups
                    .try_reserve(1)
                    .map_err(|_| allocation(1))?;
                let groups = self.cache.groups.entry(role).or_default();
                groups.try_reserve(1).map_err(|_| allocation(1))?;
                self.cache
                    .pending_groups
                    .try_reserve(1)
                    .map_err(|_| allocation(1))?;
                groups.insert(Arc::clone(&ids), group.clone());
                self.cache.pending_groups.push((role, ids));
            }
            group
        };
        if root.is_empty() && base.len() <= maximum {
            return Ok(base);
        }
        Self::overlay(base, root.into(), maximum)
    }

    fn overlay(
        base: Entries<T>,
        root: Block<T>,
        maximum: usize,
    ) -> Result<Entries<T>, CoordinatorIssue> {
        let observed = base.len().saturating_add(root.len());
        if observed > maximum {
            return Err(CoordinatorIssue::EntryLimit { observed, maximum });
        }
        if root.is_empty() {
            return Ok(base);
        }
        let mut ranks = Vec::new();
        ranks
            .try_reserve_exact(root.len())
            .map_err(|_| allocation(root.len()))?;
        for (index, (key, _)) in root.iter().enumerate() {
            let mut lo = 0;
            let mut hi = base.len();
            while lo < hi {
                let mid = lo + (hi - lo) / 2;
                match base[mid].0.cmp(key) {
                    std::cmp::Ordering::Equal => {
                        return Err(CoordinatorIssue::DuplicateEntryKey { key: *key });
                    },
                    std::cmp::Ordering::Less => lo = mid + 1,
                    std::cmp::Ordering::Greater => hi = mid,
                }
            }
            ranks.push(lo + index);
        }
        Ok(Entries(Layout::Local(Arc::new(Local {
            base,
            entries: root,
            ranks,
        }))))
    }

    fn merge_segments(&mut self, maximum: usize) -> Result<Arc<[Span<T>]>, CoordinatorIssue> {
        let mut count = 0usize;
        for block in &self.blocks {
            count = count.saturating_add(block.len());
            if count > maximum {
                return Err(CoordinatorIssue::EntryLimit {
                    observed: count,
                    maximum,
                });
            }
        }
        // A sparse range can overlap another range without duplicating
        // a key. Consume each contiguous run with a binary search.
        let mut heads = BinaryHeap::new();
        heads
            .try_reserve(self.blocks.len())
            .map_err(|_| allocation(self.blocks.len()))?;
        for (i, block) in self.blocks.iter().enumerate() {
            if let Some((key, _)) = block.first() {
                heads.push(Reverse((*key, i, 0usize)));
            }
        }
        let mut spans = Vec::new();
        let mut offset = 0;
        while let Some(Reverse((key, i, start))) = heads.pop() {
            let entries = &self.blocks[i];
            let end = match heads.peek() {
                Some(Reverse((next, _, _))) => {
                    if key == *next {
                        return Err(CoordinatorIssue::DuplicateEntryKey { key });
                    }
                    start + entries[start..].partition_point(|e| e.0 < *next)
                },
                None => entries.len(),
            };
            if end < entries.len() {
                // Even sparse segments with interleaving keys must not
                // amplify the span index or merge work without bound.
                // One unsplit run per segment is already paid for by the
                // root edge. Extra runs spend a source-wide work allowance.
                self.cache.charge_splits(1)?;
                heads.push(Reverse((entries[end].0, i, end)));
            }
            spans.try_reserve(1).map_err(|_| allocation(1))?;
            let len = end - start;
            spans.push(Span {
                entries: Arc::clone(entries),
                start,
                len,
                offset,
            });
            offset += len;
        }
        Ok(spans.into())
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
        key: None,
        group: None,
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
    selection
        .finish(root, policy.max_entries)
        .map_err(|issue| decoder.map_issue(issue))
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn interleaved_sparse_runs_share_the_work_limit() {
        let mut cache = SegmentCache {
            splits: litchi_iwa_common::WireLimits::MAX_FIELDS - 1,
            ..Default::default()
        };
        let left: Block<u32> = Arc::from([(1, 1), (3, 3)]);
        let right: Block<u32> = Arc::from([(2, 2)]);
        let mut merge = || {
            Selection {
                cache: &mut cache,
                blocks: vec![left.clone(), right.clone()],
                key: None,
                group: None,
            }
            .finish(vec![], 3)
        };
        let merged = merge().unwrap();
        assert_eq!(merged.get(2), Some(&2));
        assert_eq!(merged, Entries::from(vec![(1, 1), (2, 2), (3, 3)]));
        assert!(matches!(merge(), Err(CoordinatorIssue::EntryLimit { .. })));
    }
}

#[cfg(test)]
mod group_tests {
    use super::*;

    #[test]
    fn reordered_segments_share_one_index_and_keep_local_keys_private() {
        for count in [64u32, 256, 1024] {
            for interleaved in [false, true] {
                let mut cache = SegmentCache::default();
                for owner in 0..count {
                    let mut ids = if owner % 2 == 0 { [1, 2] } else { [2, 1] };
                    let mut selection = Selection {
                        cache: &mut cache,
                        blocks: Vec::new(),
                        key: None,
                        group: None,
                    };
                    let reused = selection.select_group(2, &mut ids).unwrap();
                    assert_eq!(reused, owner != 0);
                    if !reused {
                        for (i, id) in ids.into_iter().enumerate() {
                            let values = (1..=count)
                                .filter(|key| {
                                    let right = if interleaved {
                                        key % 2 == 0
                                    } else {
                                        *key > count / 2
                                    };
                                    right == (i == 1)
                                })
                                .map(|key| (2 * key, key))
                                .collect();
                            selection.remember((2, id), values).unwrap();
                        }
                    }
                    let local_key = 2 * owner + 1;
                    let list = selection
                        .finish(vec![(local_key, owner)], count as usize + 1)
                        .unwrap();
                    assert_eq!(list.len(), count as usize + 1);
                    assert_eq!(list.get(local_key), Some(&owner));
                    assert_eq!(list[owner as usize], (local_key, owner));
                    assert_eq!(list.get(2 * count), Some(&count));
                    cache.finish_table(true);
                }
                assert_eq!(cache.groups[&2].len(), 1);
                assert_eq!(
                    cache.splits,
                    if interleaved { count as usize / 2 } else { 0 }
                );
                let mut duplicate = Selection {
                    cache: &mut cache,
                    blocks: Vec::new(),
                    key: None,
                    group: None,
                };
                assert!(duplicate.select_group(2, &mut [2, 1]).unwrap());
                assert!(matches!(
                    duplicate.finish(vec![(2, 99)], usize::MAX),
                    Err(CoordinatorIssue::DuplicateEntryKey { key: 2 })
                ));
            }
        }
    }

    #[test]
    fn abandoned_segment_combinations_are_not_reused() {
        let mut cache = SegmentCache::default();
        let mut staged = Selection {
            cache: &mut cache,
            blocks: Vec::new(),
            key: None,
            group: None,
        };
        assert!(!staged.select_group(2, &mut [1, 2]).unwrap());
        staged.remember((2, 1), vec![(1, 1)]).unwrap();
        staged.remember((2, 2), vec![(2, 2)]).unwrap();
        staged.finish(vec![], 2).unwrap();
        cache.finish_table(false);
        assert!(cache.values.is_empty());
        assert!(cache.groups[&2].is_empty());
    }
}
