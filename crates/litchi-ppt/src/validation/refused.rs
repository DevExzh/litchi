//! Faults for which `PowerPoint` refuses a file that other readers open.

use super::{Error, POWERPOINT_DOCUMENT, RECORDS, push_issue, simple_issue};
use crate::RecordType;
use litchi_core::{IssueSeverity, ValidationIssue, ValidationLimits};
use std::collections::{BTreeMap, HashSet};

/// Report the faults of the live presentation whose newest edit is at `edit`.
pub(super) fn report(
    issues: &mut Vec<ValidationIssue>,
    document: &[u8],
    edit: u32,
    limits: ValidationLimits,
) -> Result<(), Error> {
    let Some((live, repeated)) = live(document, edit) else {
        return Ok(());
    };
    let grid = slides(document, edit, &live).any(crate::slide_order::holds_grid);
    let faults = [
        (
            repeated,
            "ppt.record.object_listed_twice",
            "The persist directories name the offset of one object more than once. PowerPoint refuses such a file; an edit of a slide repairs it.",
        ),
        (
            grid,
            "ppt.record.slide_grid_spacing",
            "A slide holds a grid spacing record, which only the document may hold. PowerPoint refuses such a file; an edit of a slide repairs it.",
        ),
    ];
    for (_, code, message) in faults.into_iter().filter(|(found, ..)| *found) {
        push_issue(
            issues,
            simple_issue(
                RECORDS,
                code,
                IssueSeverity::Warning,
                message,
                Some(POWERPOINT_DOCUMENT),
                limits,
            )?,
        )?;
    }
    Ok(())
}

/// The offsets of the live objects, and whether the directories of the chain
/// of edits name an offset twice. Nothing for a chain that is broken.
fn live(document: &[u8], mut edit: u32) -> Option<(BTreeMap<u32, u32>, bool)> {
    let mut edits = HashSet::new();
    let mut named = HashSet::new();
    let mut live = BTreeMap::new();
    let mut repeated = false;
    while edit != 0 {
        if !edits.insert(edit) {
            return None;
        }
        let atom = record(document, edit)?;
        let mut words = record(document, word(atom, 20)?)?[8..].chunks_exact(4);
        let mut next = || words.next().and_then(|bytes| word(bytes, 0));
        while let Some(run) = next() {
            for id in (run & 0xF_FFFF..).take(usize::try_from(run >> 20).ok()?) {
                let offset = next()?;
                repeated |= !named.insert(offset);
                live.entry(id).or_insert(offset);
            }
        }
        edit = word(atom, 16)?;
    }
    Some((live, repeated))
}

/// The slides that the slide list of the document names.
fn slides<'a>(
    document: &'a [u8],
    edit: u32,
    live: &BTreeMap<u32, u32>,
) -> impl Iterator<Item = &'a [u8]> {
    let find = move |id| live.get(&id).and_then(|&offset| record(document, offset));
    record(document, edit)
        .and_then(|atom| word(atom, 24))
        .and_then(find)
        .into_iter()
        .flat_map(children)
        // The list of slides has the instance 0.
        .filter(|list| list[..4] == [0x0F, 0, 0xF0, 0x0F])
        .flat_map(children)
        .filter(|entry| entry[2..4] == RecordType::SlidePersistAtom.as_u16().to_le_bytes())
        .filter_map(move |entry| find(word(entry, 8)?))
}

/// The records in a container.
fn children(container: &[u8]) -> impl Iterator<Item = &[u8]> {
    let mut rest = &container[8..];
    std::iter::from_fn(move || {
        let child = record(rest, 0)?;
        rest = &rest[child.len()..];
        Some(child)
    })
}

/// The complete record at `offset`.
fn record(document: &[u8], offset: u32) -> Option<&[u8]> {
    let record = document.get(usize::try_from(offset).ok()?..)?;
    record.get(..usize::try_from(word(record, 4)?).ok()?.checked_add(8)?)
}

fn word(bytes: &[u8], at: usize) -> Option<u32> {
    let bytes = bytes.get(at..at + 4)?;
    Some(u32::from_le_bytes(bytes.try_into().ok()?))
}
