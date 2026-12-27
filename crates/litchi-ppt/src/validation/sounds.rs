//! Strict validation of embedded sound collections.

use super::{Error, POWERPOINT_DOCUMENT, RECORDS, push_issue, simple_issue};
use crate::{Record, RecordType, sound_collection::Collection};
use litchi_core::{IssueSeverity, ValidationIssue, ValidationLimits};

pub(super) fn check(
    records: &[Record],
    issues: &mut Vec<ValidationIssue>,
    limits: ValidationLimits,
) -> Result<(), Error> {
    for document in records
        .iter()
        .filter(|r| r.record_type == RecordType::Document)
    {
        if document.children.iter().any(|child| {
            child.record_type == RecordType::SoundCollection && Collection::parse(child).is_err()
        }) {
            return push_issue(
                issues,
                simple_issue(
                    RECORDS,
                    "ppt.record.sound_invalid",
                    IssueSeverity::Error,
                    "An embedded sound collection contains invalid records or audio headers.",
                    Some(POWERPOINT_DOCUMENT),
                    limits,
                )?,
            );
        }
    }
    Ok(())
}
