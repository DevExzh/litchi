//! Keep the surviving side of a bookmark when accepting a tracked deletion.

use super::{Index, R, bad_xml, unsupported_kind};
use crate::Result;
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::{mce::InScopeNamespaces, private::in_scope_declarations};
use quick_xml::{NsReader, events::Event};
use std::{collections::HashMap, ops::Range};

fn deletion(
    edits: &[(Range<usize>, Vec<u8>)],
    selected: &HashMap<usize, R>,
    at: usize,
) -> Option<usize> {
    let edit = edits
        .partition_point(|(r, _)| r.start <= at)
        .checked_sub(1)?;
    (selected.get(&edits[edit].0.start) == Some(&R::Delete)).then_some(edit)
}

/// Whether a run ends in `range` outside the edits. Both ends of `range` are
/// in removed markup.
fn keeps_run(xml: &[u8], edits: &[(Range<usize>, Vec<u8>)], range: Range<usize>) -> bool {
    let first = edits.partition_point(|(r, _)| r.end <= range.start);
    let last = edits.partition_point(|(r, _)| r.start <= range.end);
    edits
        .get(first..last)
        .unwrap_or_default()
        .windows(2)
        .any(|pair| {
            let kept = xml.get(pair[0].0.end..pair[1].0.start).unwrap_or_default();
            memchr::memmem::find_iter(kept, b"</").any(|at| {
                let name = kept[at + 2..].split(|b| *b == b'>').next();
                name.is_some_and(|name| {
                    let name = name.trim_ascii_end();
                    name == b"r" || name.ends_with(b":r")
                })
            })
        })
}

/// The removed `ends` of a bookmark around text that stays, each with its
/// deletion.
pub(super) fn lost(
    index: &Index<'_>,
    edits: &[(Range<usize>, Vec<u8>)],
    selected: &HashMap<usize, R>,
    ends: [(usize, bool); 2],
) -> Option<Vec<(usize, usize)>> {
    let [start, end] = ends.map(|(marker, _)| index.elements[marker].start);
    if ends.iter().all(|(_, gone)| *gone) && !keeps_run(index.xml, edits, start..end) {
        return None;
    }
    ends.into_iter()
        .filter(|(_, gone)| *gone)
        .map(|(marker, _)| {
            deletion(edits, selected, index.elements[marker].start).map(|edit| (marker, edit))
        })
        .collect()
}

/// Replace the deletion of each lost endpoint with its marker, preserving the
/// source order even for overlapping bookmarks. A bookmark without text that
/// stays is not among the `markers`.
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
