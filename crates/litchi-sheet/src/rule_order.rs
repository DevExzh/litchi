//! Worksheet-wide ordering of conditional-format rules.

use std::collections::BTreeSet;

/// A priority edit identifying the selected rule by its original, unique priority.
/// Moving into an occupied position shifts only the intervening priorities.
pub struct RuleOrder {
    source: u32,
    target: u32,
    shift: bool,
}

impl RuleOrder {
    /// Check the complete priority directory before preparing any replacements.
    /// No edit is available for missing, duplicate, zero or out-of-range priorities.
    pub fn new(
        source: u32,
        target: u32,
        priorities: impl IntoIterator<Item = u32>,
    ) -> Option<Self> {
        let mut seen = BTreeSet::new();
        if !(1..=i32::MAX as u32).contains(&target) {
            return None;
        }
        for value in priorities {
            if !(1..=i32::MAX as u32).contains(&value) || !seen.insert(value) {
                return None;
            }
        }
        seen.contains(&source).then(|| Self {
            source,
            target,
            shift: seen.contains(&target),
        })
    }

    /// The priority after this move, independent of the rule's physical order.
    pub fn apply(&self, priority: u32) -> u32 {
        if priority == self.source {
            self.target
        } else if self.shift && priority > self.source && priority <= self.target {
            priority - 1
        } else if self.shift && priority >= self.target && priority < self.source {
            priority + 1
        } else {
            priority
        }
    }
}

#[cfg(test)]
mod tests {
    use super::RuleOrder;

    #[test]
    fn occupied_and_sparse_intervals_are_unambiguous() {
        let before = [6, 2, 3, 1];
        let apply = |from, to| before.map(|n| RuleOrder::new(from, to, before).unwrap().apply(n));
        assert_eq!(apply(6, 2), [2, 3, 4, 1]);
        assert_eq!(apply(2, 6), [5, 6, 2, 1]);
        assert_eq!(apply(2, 5), [6, 5, 3, 1]);
        assert!(RuleOrder::new(1, 2, [1, 2, 1]).is_none());
    }
}
