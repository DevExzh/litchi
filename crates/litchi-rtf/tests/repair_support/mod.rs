//! Shared assertion for malformed-input tests under the tolerance contract.
//!
//! A parameter-shape deviation (a parameter on a flag, a nonbinary toggle,
//! or a missing value) is repaired the way Word repairs it and recorded,
//! rather than rejected. Malformed-input tests therefore accept either
//! outcome for such sources: a hard error, or a successful parse whose only
//! repairs are recorded parameter defects.

#![allow(
    dead_code,
    reason = "each test binary includes this module and uses a subset of it"
)]

use litchi_rtf::leniency::{Defect, ToleranceReport};

pub(crate) trait Outcome {
    fn tolerance_report(&self) -> Option<&ToleranceReport>;
}

impl Outcome for litchi_rtf::Result<litchi_rtf::raw::Tree<'_>> {
    fn tolerance_report(&self) -> Option<&ToleranceReport> {
        self.as_ref()
            .ok()
            .map(litchi_rtf::raw::Tree::tolerance_report)
    }
}

impl Outcome for litchi_rtf::Result<litchi_rtf::Package> {
    fn tolerance_report(&self) -> Option<&ToleranceReport> {
        self.as_ref()
            .ok()
            .map(litchi_rtf::Package::tolerance_report)
    }
}

/// Whether the source was rejected, or accepted only through recorded
/// Word-compatible parameter repairs.
pub(crate) fn rejected_or_parameter_repaired(outcome: &impl Outcome) -> bool {
    outcome.tolerance_report().is_none_or(|report| {
        !report.is_clean()
            && report
                .iter()
                .all(|tolerated| matches!(tolerated.defect, Defect::Parameter(_)))
    })
}

/// Parse `source` with the default options and assert that it opens with
/// `defect` among its recorded repairs.
pub(crate) fn assert_repaired(source: &str, defect: impl Into<Defect>) {
    let defect = defect.into();
    let tree = litchi_rtf::raw::Tree::parse(source, litchi_rtf::read::OpenOptions::default())
        .unwrap_or_else(|error| panic!("rejected {source}: {error}"));
    assert!(
        tree.tolerance_report()
            .iter()
            .any(|tolerated| tolerated.defect == defect),
        "{source} did not record {defect:?}: {:?}",
        tree.tolerance_report()
    );
}
