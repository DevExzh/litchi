//! Keep the large before/after records for cleared caches out of the
//! worksheet writer's peak. The source store lives through verification.

use super::super::{Action, Change, Payload, State, Workbook};
use crate::cell::{Cell, Stored};

#[derive(Default)]
pub(in crate::workbook::edit) struct Cleared<'a>(Vec<(usize, &'a Stored)>);

impl<'a> Cleared<'a> {
    pub(in crate::workbook::edit) fn defer(
        &mut self,
        at: usize,
        before: Option<&'a Stored>,
        action: &Action,
    ) -> bool {
        if let Action::Update {
            payload: Some(Payload::Cache(None)),
            style: None,
        } = action
            && let Some(stored) = before
            && matches!(&stored.cell, Cell::Formula(f) if f.cached().is_some())
        {
            self.0.push((at, stored));
            return true;
        }
        false
    }

    pub(in crate::workbook::edit) fn record(
        self,
        changes: &mut Vec<Change>,
        sheet: &str,
        book: &Workbook,
    ) {
        let Some(&(start, _)) = self.0.first() else {
            return;
        };
        // Each position counts only ordinary changes, even if many cleared
        // formulas share a position between two explicit edits.
        let mut tail = changes.split_off(start).into_iter();
        changes.reserve(self.0.len() + tail.len());
        let mut next = start;
        for (pos, stored) in self.0 {
            for change in tail.by_ref().take(pos - next) {
                changes.push(change);
            }
            next = pos;
            changes.push(Change::Cell {
                sheet: sheet.into(),
                address: stored.address,
                before: State::read(Some(stored), book),
                after: State::after(Some(stored), &super::clear(), book),
            });
        }
        changes.extend(tail);
    }
}
