//! Selection and label accounting shared by Excel pivot readers.

use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::{Arc, OnceLock};

/// A navigation or worksheet read owns one allowance. A view that cannot
/// fit keeps its binding and leaves the allowance for smaller views.
#[derive(Debug)]
pub struct LabelBudget(OnceLock<Arc<AtomicUsize>>);

impl Default for LabelBudget {
    fn default() -> Self {
        Self::new()
    }
}

impl LabelBudget {
    pub const fn new() -> Self {
        Self(OnceLock::new())
    }

    // Only pivot reads allocate a shared counter. The query and all
    // worksheet iterators it starts draw from this same counter.
    fn counter(&self) -> &Arc<AtomicUsize> {
        self.0
            .get_or_init(|| Arc::new(AtomicUsize::new(32 * 1024 * 1024)))
    }

    /// Count every referenced name before making any copies. Charge at
    /// least a string slot even for empty labels and synthetic field names.
    pub fn admit(
        &self,
        names: &[String],
        indexes: &mut dyn Iterator<Item = u32>,
        captions: &mut dyn Iterator<Item = usize>,
    ) -> bool {
        let mut bytes = 0usize;
        let mut add = |len: usize| {
            bytes = bytes.saturating_add(len.max(size_of::<String>()));
        };
        for name in names {
            add(name.len());
        }
        for i in indexes {
            add(names.get(i as usize).map_or(0, String::len));
        }
        for len in captions {
            add(len);
        }
        self.counter()
            .fetch_update(Ordering::Relaxed, Ordering::Relaxed, |n| {
                n.checked_sub(bytes)
            })
            .is_ok()
    }
}

impl Clone for LabelBudget {
    fn clone(&self) -> Self {
        Self(OnceLock::from(Arc::clone(self.counter())))
    }
}
