//! Formatting a word target does not hold, collected by property.

use std::ops::RangeInclusive;

use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};

/// Counts the places where each property was lost. A property gives one
/// finding for the whole document, however often it occurs.
#[derive(Default)]
pub(super) struct Ledger(Vec<(Category, &'static str, u32)>);

impl Ledger {
    /// Notes that one place lost `property`. Out of line because it has many
    /// callers.
    #[inline(never)]
    pub(super) fn note(&mut self, category: Category, property: &'static str) {
        match self
            .0
            .iter_mut()
            .find(|entry| entry.0 == category && entry.1 == property)
        {
            Some(entry) => entry.2 = entry.2.saturating_add(1),
            None => self.0.push((category, property, 1)),
        }
    }

    /// Notes each property whose condition holds.
    pub(super) fn note_all(&mut self, category: Category, losses: &[(bool, &'static str)]) {
        for &(lost, property) in losses {
            if lost {
                self.note(category, property);
            }
        }
    }

    /// Whether `value` lies in `limits`. Notes `property` as lost if not.
    #[inline(never)]
    pub(super) fn holds(
        &mut self,
        category: Category,
        property: &'static str,
        value: i32,
        limits: RangeInclusive<i32>,
    ) -> bool {
        let held = limits.contains(&value);
        if !held {
            self.note(category, property);
        }
        held
    }

    /// Reports what was noted.
    pub(super) fn report(&mut self, recorder: &mut Recorder<'_>) -> Result<()> {
        for (category, name, count) in std::mem::take(&mut self.0) {
            recorder.degraded(
                category,
                Location::Document,
                Reason::FormattingProperty { name, count },
            )?;
        }
        Ok(())
    }
}
