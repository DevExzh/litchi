//! Preserve untouched ZIP members for layout edits in content.xml.
use super::{NodeEdit, Splice};
use litchi_odf_common::package::edit::MAX_CONTENT_REPLACEMENT_BYTES;

pub(super) fn changes_layout(edit: &NodeEdit) -> bool {
    edit.update_merges
        || edit.numbering.is_some()
        || edit.paragraph_properties.as_ref().is_some_and(|p| {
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

impl crate::body::Body<'_> {
    /// Whether the document provides a container for derived automatic styles.
    #[must_use]
    pub fn has_automatic_styles(self) -> bool {
        !matches!(
            self.tree().automatic_insert,
            super::AutomaticInsert::Create(_)
        )
    }
}

// Minimal documents can omit style and formatting prefixes on the root.
// Bind missing names only on the declaration that uses them.
pub(super) fn declare(style: &mut String, p: &super::Prefixes) {
    use super::Ns;
    bind(style, p, &[Ns::Style, Ns::Fo]);
}

pub(super) fn bind(style: &mut String, p: &super::Prefixes, names: &[super::Ns]) {
    use super::xml;
    for &ns in names {
        if !p.is_bound(ns)
            && let Some(end) = xml::tag_end(style.as_bytes(), 0)
        {
            let tag = &style[..end];
            if !xml::attributes(tag).any(|(k, _)| k.strip_prefix("xmlns:") == Some(p.prefix(ns))) {
                let pos = end - if tag.ends_with("/>") { 2 } else { 1 };
                style.insert_str(pos, &format!(" xmlns:{}=\"{}\"", p.prefix(ns), ns.uri()));
            }
        }
    }
}
