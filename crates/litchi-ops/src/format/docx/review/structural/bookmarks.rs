//! Keep the surviving side of a bookmark when accepting a tracked deletion.

use super::{Index, R, bad_xml, unsupported_kind};
use crate::Result;
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::{mce::InScopeNamespaces, private::in_scope_declarations};
use quick_xml::{NsReader, events::Event};
use std::{collections::HashMap, ops::Range};

pub(super) fn deletion(
    edits: &[(Range<usize>, Vec<u8>)],
    selected: &HashMap<usize, R>,
    at: usize,
) -> Option<usize> {
    let edit = edits
        .partition_point(|(r, _)| r.start <= at)
        .checked_sub(1)?;
    (selected.get(&edits[edit].0.start) == Some(&R::Delete)).then_some(edit)
}

/// Both endpoints can be in different deletions, in which case there is
/// nothing to retain. For a single lost endpoint, replace its deletion with
/// the marker, preserving the source order even for overlapping bookmarks.
pub(super) fn retain(
    index: &Index<'_>,
    edits: &mut [(Range<usize>, Vec<u8>)],
    mut markers: Vec<(usize, usize)>,
    budget: usize,
) -> Result<()> {
    if markers.is_empty() {
        return Ok(());
    }
    markers.sort_unstable();
    let mut reader = NsReader::from_reader(index.xml);
    let origin = ReaderOrigin::of(index.xml);
    let mut remaining = budget;
    for (i, edit) in markers {
        let marker = &index.elements[i];
        if !index.xml[marker.head..marker.tail]
            .iter()
            .all(u8::is_ascii_whitespace)
        {
            return Err(unsupported_kind(
                R::Delete,
                "repair the nonempty bookmark marker in Word",
            ));
        }
        // A deleted wrapper may declare the marker's namespace. Resolve
        // all the bindings in one pass through the original part.
        loop {
            let at = origin.offset(reader.buffer_position());
            let event = reader.read_event().map_err(bad_xml)?;
            if matches!(event, Event::Eof) {
                return Err(unsupported_kind(R::Delete, "repair the bookmark in Word"));
            }
            if at == Some(marker.start) {
                break;
            }
        }
        let mut scope = in_scope_declarations(reader.resolver());
        let xml = &index.xml[marker.range()];
        scope.retain(|(p, _)| p.is_empty() || memchr::memmem::find(xml, p).is_some());
        let bytes = InScopeNamespaces::from_declarations(scope)
            .make_self_contained(xml, &Default::default())
            .map_err(litchi_docx::Error::from)?;
        remaining = remaining
            .checked_sub(bytes.len())
            .ok_or(crate::transaction::Error::Limit {
                kind: crate::transaction::LimitKind::SnapshotBytes,
                observed: budget.saturating_add(1),
                maximum: budget,
            })?;
        edits[edit].1.extend_from_slice(&bytes);
    }
    Ok(())
}
