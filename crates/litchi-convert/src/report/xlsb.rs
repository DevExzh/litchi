//! Per-sheet XLSB conversion losses, independent of the diagnostic sample.

use super::{Category, Finding, Location, Recorder, Report};
use std::collections::BTreeMap;

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub(super) struct Warnings(BTreeMap<(Option<usize>, Category), (Box<Finding>, u64)>);

impl Warnings {
    pub(super) fn count(&mut self, finding: &Finding, count: u64) {
        let sheet = match finding.location {
            Location::Sheet { sheet }
            | Location::SheetObject { sheet, .. }
            | Location::Cell { sheet, .. }
            | Location::Range { sheet, .. }
            | Location::Column { sheet, .. }
            | Location::Row { sheet, .. } => Some(sheet),
            _ => None,
        };
        let (example, total) = self
            .0
            .entry((sheet, finding.category))
            .or_insert_with(|| (Box::new(finding.clone()), 0));
        *total = total.saturating_add(count);
        if finding.severity > example.severity {
            example.as_mut().clone_from(finding);
        }
    }
}

impl Recorder<'_> {
    pub(crate) fn track_xlsb_losses(&mut self) {
        self.report.xlsb = Some(Box::default());
    }
}

impl Report {
    /// One example of the most severe loss and the number of findings per
    /// sheet and category when converting to or from XLSB. Includes omitted findings.
    pub fn xlsb_warnings(&self) -> impl Iterator<Item = (&Finding, u64)> {
        self.xlsb
            .iter()
            .flat_map(|warnings| warnings.0.values())
            .map(|(finding, count)| (finding.as_ref(), *count))
    }

    pub(super) fn merge_xlsb(&mut self, other: &Self) {
        for (finding, count) in other.xlsb_warnings() {
            self.xlsb
                .get_or_insert_with(Box::default)
                .count(finding, count);
        }
    }
}
