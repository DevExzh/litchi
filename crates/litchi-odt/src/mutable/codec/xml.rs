//! XML snapshot primitives used by mutable semantic operations.

use super::super::model::MutableDocument;
use litchi_core::Result;
use std::borrow::Cow;

/// Apply a read-only operation to the current content snapshot.
pub(super) fn with_content_snapshot<T>(
    document: &MutableDocument,
    operation: impl FnOnce(&str) -> Result<T>,
) -> Result<T> {
    operation(&content_snapshot(document)?)
}

// Every caller compiles its operation into the function above, so that the
// choice of the source stays here.
#[inline(never)]
fn content_snapshot(document: &MutableDocument) -> Result<Cow<'_, str>> {
    Ok(match document.content_xml.as_deref() {
        Some(xml) => Cow::Borrowed(xml),
        None => Cow::Owned(document.checked_generated_content_xml()?),
    })
}
