//! Preserve untouched ZIP members for a paragraph layout edit in content.xml.
use super::{NodeEdit, Splice};
use litchi_odf_common::package::edit::MAX_CONTENT_REPLACEMENT_BYTES;

pub(super) fn changes_layout(edit: &NodeEdit) -> bool {
    edit.paragraph_properties.as_ref().is_some_and(|p| {
        !p.edges.is_empty()
            || p.tab_stops.is_some()
            || p.contextual_spacing.is_some()
            || p.shading.is_some()
    })
}

/// The single-member publisher checks the assembled XML against the exact
/// source slices. Larger parts keep the regular bounded splice publisher.
pub(super) fn candidate(source: &str, splices: &[Splice]) -> Option<String> {
    let len = splices.iter().try_fold(source.len(), |len, splice| {
        len.checked_sub(splice.range.len())?
            .checked_add(splice.bytes.len())
    })?;
    if len > MAX_CONTENT_REPLACEMENT_BYTES {
        return None;
    }
    let mut xml = String::with_capacity(len);
    let mut offset = 0;
    for splice in splices {
        xml.push_str(&source[offset..splice.range.start]);
        xml.push_str(&splice.bytes);
        offset = splice.range.end;
    }
    xml.push_str(&source[offset..]);
    Some(xml)
}
