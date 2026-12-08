//! Shared storage for character and paragraph formatting runs.
use std::{collections::HashMap, ops::Deref, sync::Arc};

#[derive(Debug)]
pub(crate) struct BinRun<F, H = ()> {
    pub(crate) start_cp: u32,
    pub(crate) end_cp: u32,
    pub(crate) format: Arc<F>,
    pub(crate) height: H,
}

impl<F, H> Deref for BinRun<F, H> {
    type Target = F;
    fn deref(&self) -> &F {
        &self.format
    }
}

/// Repeated pairs of FKP and fast-save bytes have the same interpretation
/// within a document. Only cache clean reads so every repair keeps its order
/// and the page where it occurred.
pub(super) struct FormatCache<'a, F>(HashMap<(&'a [u8], &'a [u8]), Arc<F>>);

impl<'a, F> FormatCache<'a, F> {
    pub(super) fn new() -> Self {
        Self(HashMap::new())
    }

    pub(super) fn resolve(
        &mut self,
        page_slot: &mut Option<Arc<F>>,
        grpprl: &'a [u8],
        modifier: &'a [u8],
        parse: impl FnOnce() -> (F, bool),
    ) -> Arc<F> {
        if modifier.is_empty()
            && let Some(stored) = page_slot
        {
            return Arc::clone(stored);
        }
        let key = (grpprl, modifier);
        if let Some(found) = self.0.get(&key) {
            if modifier.is_empty() {
                *page_slot = Some(Arc::clone(found));
            }
            return Arc::clone(found);
        }
        let (format, clean) = parse();
        let format = Arc::new(format);
        if clean {
            // Bound scratch space when every run defines different formatting.
            if self.0.len() == 4096 {
                self.0.clear();
            }
            self.0.insert(key, Arc::clone(&format));
            if modifier.is_empty() {
                *page_slot = Some(Arc::clone(&format));
            }
        }
        format
    }
}

pub(super) fn normalize<F, H>(runs: &mut Vec<BinRun<F, H>>) {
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
