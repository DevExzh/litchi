//! Continues a run in several native edits when its patch grows too large.
//!
//! A native XLS patch stores its operations as JSON of bounded size, which
//! long texts can fill before the run reaches its other limits. Only the
//! native edit knows the exact size, and it checks it before it rebuilds the
//! workbook, so a run is divided after a refusal and never on an estimate.

use super::super::{NativeValue, Result, StepPatch, WriteCommit, Xls};
use super::super::{finish_commit, native_edit_error};
use super::{Action, Item, apply_item, locate_failure};
use crate::error::Error;
use crate::transaction::SemanticLimits;

/// The patch size the native edit allows, when it refused `error` for it.
pub(super) fn exceeded(error: &litchi_xls::package::edit::Error) -> Option<usize> {
    match error {
        litchi_xls::package::edit::Error::Limit {
            kind: litchi_xls::LimitKind::PatchBytes,
            maximum,
            ..
        } => Some(*maximum),
        _ => None,
    }
}

/// The unit of [`Parts::cost`].
const COST_UNIT: usize = 16;

/// A run that one native edit cannot hold. Each call of [`Self::next`]
/// commits as many further items as one patch holds, so that the caller can
/// release every intermediate workbook before the next one is built.
pub(crate) struct Parts {
    /// The workbook after the parts committed so far.
    current: Xls,
    items: Vec<Item>,
    /// How many of `items` are committed.
    done: usize,
    limits: SemanticLimits,
    /// What the parts committed so far leave of the snapshot budget.
    remaining: usize,
    /// The size limit of one patch.
    capacity: usize,
    /// Patch bytes for each [`COST_UNIT`] bytes of [`weight`], measured on
    /// the last part.
    cost: usize,
}

impl Parts {
    pub(super) fn new(
        base: Xls,
        items: Vec<Item>,
        limits: SemanticLimits,
        remaining: usize,
        capacity: usize,
    ) -> Self {
        Self {
            current: base,
            items,
            done: 0,
            limits,
            remaining,
            capacity,
            // A patch repeats a text up to four times: before and after the
            // change, forward and inverse.
            cost: 4 * COST_UNIT,
        }
    }

    /// The next commit and the item index of its first command.
    pub(crate) fn next(&mut self) -> Result<Option<(usize, WriteCommit)>> {
        let rest = &self.items[self.done..];
        let Some(first) = rest.first().map(|item| item.index) else {
            return Ok(None);
        };
        let mut count = self.fitting(rest);
        loop {
            let part = &rest[..count];
            let source = self
                .current
                .editable_package_for_write_with_snapshot_limit(self.remaining)
                .map_err(|error| error.with_item(first))?;
            let mut edit = source.edit().map_err(native_edit_error)?;
            for item in part {
                apply_item(&mut edit, item).map_err(|error| error.with_item(item.index))?;
            }
            self.current.check_source_for_write()?;
            let native = edit.commit();
            if let Err(error) = &native
                && count > 1
                && exceeded(error).is_some()
            {
                count /= 2;
                continue;
            }
            let commit = native
                .map_err(native_edit_error)
                .and_then(|native| {
                    let limits = self.limits.with_snapshot_budget(self.remaining);
                    finish_commit(&self.current, native, count, &limits)
                })
                .map_err(|error: Error| locate_failure(&self.current, &source, part, error))?;
            if let StepPatch::Primary(patch) = &commit.patch {
                let weight: usize = part.iter().map(weight).sum();
                // Rounded up, so the next part stays a little below the limit.
                self.cost = patch.semantic().retained_bytes() * COST_UNIT / weight.max(1) + 1;
            }
            self.remaining = self.remaining.saturating_sub(commit.snapshot_bytes);
            self.current = commit.after.clone();
            self.done += count;
            return Ok(Some((first, commit)));
        }
    }

    /// How many of `items` one patch holds at the current cost, at least one.
    fn fitting(&self, items: &[Item]) -> usize {
        let mut room = self.capacity.saturating_mul(COST_UNIT) / self.cost;
        items
            .iter()
            .take_while(|item| {
                let weight = weight(item);
                let fits = weight <= room;
                room = room.saturating_sub(weight);
                fits
            })
            .count()
            .max(1)
    }
}

/// The share of an item in the size of a patch: its text and a constant for
/// the names and fingerprints of the change.
fn weight(item: &Item) -> usize {
    let text = match &item.plan.action {
        Action::Set(NativeValue::Text(text)) => text.len(),
        _ => 0,
    };
    text.saturating_add(256)
}
