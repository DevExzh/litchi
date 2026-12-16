//! Immutable, source-scoped backing for segmented data lists.
//! The ordinary coordinator still proves each root and each physical
//! segment. Publishing a list links ranges instead of copying their values.

use super::{AllocationTarget, CoordinatorIssue, ListDecoder, ListReadPolicy, Message};
use std::cmp::Reverse;
use std::collections::{BinaryHeap, HashMap};
use std::sync::Arc;

type Block<T> = Arc<[(u32, T)]>;

/// One immutable package's validated segments, separated by list role.
#[derive(Debug)]
pub struct SegmentCache<T> {
    values: HashMap<(i32, u64), Block<T>>,
    pending: Vec<(i32, u64)>,
    splits: usize,
}

impl<T> Default for SegmentCache<T> {
    fn default() -> Self {
        Self {
            values: HashMap::new(),
            pending: Vec::new(),
            splits: 0,
        }
    }
}

impl<T> SegmentCache<T> {
    /// Commit or discard entries staged since the previous table boundary.
    pub fn finish_table(&mut self, committed: bool) {
        if !committed {
            for key in self.pending.drain(..) {
                self.values.remove(&key);
            }
        } else {
            self.pending.clear();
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
#[derive(Debug, Clone)]
pub struct Entries<T>(Layout<T>);

#[derive(Debug, Clone, PartialEq, Eq)]
enum Layout<T> {
    Flat(Block<T>),
    Spans(Arc<[Span<T>]>),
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
        if self.blocks.is_empty() {
            return Ok(root.into());
        }
        if !root.is_empty() {
            self.blocks.try_reserve(1).map_err(|_| allocation(1))?;
            self.blocks.push(root.into());
        }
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
        if self.blocks.len() == 1
            && let Some(block) = self.blocks.pop()
        {
            return Ok(Entries(Layout::Flat(block)));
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
                let maximum = litchi_iwa_common::WireLimits::MAX_FIELDS;
                if self.cache.splits >= maximum {
                    return Err(CoordinatorIssue::EntryLimit {
                        observed: self.cache.splits.saturating_add(1),
                        maximum,
                    });
                }
                self.cache.splits += 1;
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
        Ok(Entries(Layout::Spans(spans.into())))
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
            }
            .finish(vec![], 3)
        };
        let merged = merge().unwrap();
        assert_eq!(merged.get(2), Some(&2));
        assert_eq!(merged, Entries::from(vec![(1, 1), (2, 2), (3, 3)]));
        assert!(matches!(merge(), Err(CoordinatorIssue::EntryLimit { .. })));
    }
}
