//! Shared prefix and append-only suffix of a paragraph layout. A rescan or
//! middle splice supplies a new prefix. Appends coalesce equal-sized suffix
//! chunks so a retained revision can be branched without copying its prefix.

use std::ops::Index;
use std::sync::Arc;

#[derive(Clone)]
pub(in crate::document) struct ParagraphIndex<T> {
    prefix: Arc<[T]>,
    suffix: Arc<[Chunk<T>]>,
    len: usize,
}

#[derive(Clone)]
struct Chunk<T> {
    start: usize,
    entries: Arc<[T]>,
}

impl<T> From<Vec<T>> for ParagraphIndex<T> {
    fn from(entries: Vec<T>) -> Self {
        Self {
            len: entries.len(),
            prefix: entries.into(),
            suffix: Arc::default(),
        }
    }
}

impl<T> ParagraphIndex<T> {
    pub(in crate::document) const fn len(&self) -> usize {
        self.len
    }

    pub(in crate::document) fn get(&self, index: usize) -> Option<&T> {
        if index < self.prefix.len() {
            return self.prefix.get(index);
        }
        let end = self.suffix.partition_point(|chunk| chunk.start <= index);
        let chunk = self.suffix.get(end.checked_sub(1)?)?;
        chunk.entries.get(index - chunk.start)
    }

    pub(in crate::document) fn iter(&self) -> impl Iterator<Item = &T> {
        self.prefix
            .iter()
            .chain(self.suffix.iter().flat_map(|chunk| chunk.entries.iter()))
    }
}

impl<T: Clone> ParagraphIndex<T> {
    pub(super) fn appended(&self, entries: Vec<T>) -> Self {
        if entries.is_empty() {
            return self.clone();
        }
        let len = self.len + entries.len();
        // Merge the small trailing chunks in order, retaining every larger
        // chunk and the original scanned layout by reference.
        let mut start = self.len;
        let mut keep = self.suffix.len();
        while keep > 0 && self.suffix[keep - 1].entries.len() <= len - start {
            keep -= 1;
            start = self.suffix[keep].start;
        }
        let mut chunks = self.suffix[..keep].to_vec();
        let entries = if keep == self.suffix.len() {
            entries
        } else {
            let mut merged = Vec::with_capacity(len - start);
            for chunk in &self.suffix[keep..] {
                merged.extend_from_slice(&chunk.entries);
            }
            merged.extend(entries);
            merged
        };
        chunks.push(Chunk {
            start,
            entries: entries.into(),
        });
        Self {
            prefix: self.prefix.clone(),
            suffix: chunks.into(),
            len,
        }
    }
}

impl<T> Index<usize> for ParagraphIndex<T> {
    type Output = T;

    fn index(&self, index: usize) -> &T {
        self.get(index).expect("paragraph index is in bounds")
    }
}
