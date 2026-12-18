//! Shared storage for character and paragraph formatting runs.
use std::{
    collections::{HashMap, hash_map::Entry},
    ops::Deref,
};

#[derive(Debug, Clone, Copy)]
pub(crate) struct BinRun<F, H = ()> {
    pub(crate) start_cp: u32,
    pub(crate) end_cp: u32,
    pub(crate) format: F,
    pub(crate) height: H,
}

impl<F: Deref, H> Deref for BinRun<F, H> {
    type Target = F::Target;
    fn deref(&self) -> &Self::Target {
        &self.format
    }
}

/// Repeated pairs of FKP and fast-save bytes have the same interpretation
/// within a document. Only cache clean reads so every repair keeps its order
/// and the page where it occurred.
pub(super) struct FormatCache<'a, F>(HashMap<(&'a [u8], &'a [u8]), F>);

impl<'a, F: Clone> FormatCache<'a, F> {
    pub(super) fn new() -> Self {
        Self(HashMap::new())
    }

    // Keep hits on a shared FKP slot independent of the hash table and
    // of the decoder's stack frame.
    #[inline]
    pub(super) fn resolve(
        &mut self,
        page_slot: &mut Option<F>,
        grpprl: &'a [u8],
        modifier: &'a [u8],
        parse: impl FnOnce() -> (F, bool),
    ) -> F {
        if modifier.is_empty()
            && let Some(stored) = page_slot
        {
            return stored.clone();
        }
        self.resolve_bytes(page_slot, grpprl, modifier, parse)
    }

    fn resolve_bytes(
        &mut self,
        page_slot: &mut Option<F>,
        grpprl: &'a [u8],
        modifier: &'a [u8],
        parse: impl FnOnce() -> (F, bool),
    ) -> F {
        let key = (grpprl, modifier);
        // At a growth boundary, only allocate for a clean cache miss.
        // Entry would reserve space before checking for a hit or repair.
        let format = if self.0.len() == self.0.capacity() || self.0.len() == 4096 {
            if let Some(found) = self.0.get(&key) {
                found.clone()
            } else {
                let (format, clean) = parse();
                if !clean {
                    return format;
                }
                if self.0.len() == 4096 {
                    self.0.clear();
                }
                self.0.insert(key, format.clone());
                format
            }
        } else {
            match self.0.entry(key) {
                Entry::Occupied(entry) => entry.get().clone(),
                Entry::Vacant(entry) => {
                    let (format, clean) = parse();
                    if !clean {
                        return format;
                    }
                    entry.insert(format.clone());
                    format
                },
            }
        };
        if modifier.is_empty() {
            *page_slot = Some(format.clone());
        }
        format
    }
}

pub(super) fn normalize<F, H>(runs: &mut Vec<BinRun<F, H>>) {
    let mut end = 0;
    if runs.iter().all(|run| {
        let disjoint = end <= run.start_cp && run.start_cp < run.end_cp;
        end = run.end_cp;
        disjoint
    }) {
        return;
    }
    runs.sort_unstable_by_key(|run| (run.start_cp, run.end_cp));
    let mut last_end = 0;
    runs.retain_mut(|run| {
        run.start_cp = run.start_cp.max(last_end);
        if run.start_cp >= run.end_cp {
            return false;
        }
        last_end = run.end_cp;
        true
    });
}

#[cfg(test)]
mod tests {
    use super::FormatCache;

    #[test]
    fn clean_hits_share_slots_but_repairs_and_piece_modifiers_do_not() {
        let mut cache = FormatCache::new();
        let mut slot = None;
        for occurrence in [1, 2] {
            assert_eq!(
                cache.resolve(&mut slot, b"run", b"", || (occurrence, false)),
                occurrence
            );
            assert!(slot.is_none());
            assert_eq!(cache.0.capacity(), 0);
        }
        assert_eq!(cache.resolve(&mut slot, b"run", b"piece", || (3, true)), 3);
        assert!(slot.is_none());
        assert_eq!(cache.resolve(&mut slot, b"run", b"", || (4, true)), 4);
        assert_eq!(slot, Some(4));
        assert_eq!(
            cache.resolve(&mut slot, b"run", b"piece", || unreachable!()),
            3
        );
        assert_eq!(cache.resolve(&mut slot, b"run", b"", || unreachable!()), 4);
        let mut other = None;
        assert_eq!(cache.resolve(&mut other, b"run", b"", || unreachable!()), 4);
        assert_eq!(other, Some(4));
    }

    #[test]
    fn cache_limit_only_evicts_on_a_clean_miss() {
        let keys: Vec<_> = (0u32..=4096).map(u32::to_le_bytes).collect();
        let mut cache = FormatCache::new();
        for (i, key) in keys[..4096].iter().enumerate() {
            assert_eq!(cache.resolve(&mut None, key, b"", || (i, true)), i);
        }
        assert_eq!(cache.resolve(&mut None, &keys[4096], b"", || (9, false)), 9);
        assert_eq!(
            cache.resolve(&mut None, &keys[0], b"", || unreachable!()),
            0
        );
        assert_eq!(
            cache.resolve(&mut None, &keys[4096], b"", || (10, true)),
            10
        );
        assert_eq!(cache.0.len(), 1);
    }
}
