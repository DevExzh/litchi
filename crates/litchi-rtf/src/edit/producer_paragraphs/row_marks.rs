//! Word rejects a deleted body mark that still carries the row's \intbl.
//! Restore its reset before cutting a changed body, leaving the revision intact.

use super::{Error, Package};
use crate::edit::{run_format, splice_body_ranges};
use crate::model::provenance::RowMark;

pub(super) fn restore(source: &Package) -> Result<Option<Package>, Error> {
    let mut offsets = Vec::new();
    for mark in &source.model().text_provenance().row_marks {
        if let RowMark::Body(at) = mark {
            offsets.push(*at);
        }
    }
    if offsets.is_empty() {
        return Ok(None);
    }
    let bytes = source.source_bytes().ok_or(Error::PatchConflict)?;
    if let Some(view) = run_format::run_transport(bytes)? {
        run_format::byte_offsets(&view, offsets.iter_mut())?;
    }
    let mut edits = Vec::with_capacity(offsets.len());
    for at in offsets {
        if !bytes
            .get(at..)
            .is_some_and(|tail| tail.starts_with(br"\deleted"))
        {
            return Err(super::order::boundary());
        }
        edits.push((at..at, br"\pard".to_vec()));
    }
    let bytes = splice_body_ranges(bytes, &edits, source.limits())?;
    Ok(Some(Package::from_owned_bytes_with_options(
        bytes,
        source.options(),
    )?))
}
