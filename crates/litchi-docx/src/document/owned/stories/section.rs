//! Materialize links to inherited stories without modifying their package parts.
use super::{
    Role, STRICT_WORD_NAMESPACE, escape, insert_reference, local_of, relationships_namespace,
};
use crate::document::{Error, Result, Snapshot};
use crate::section::{Ownership, Reference, layout};
use std::fmt::Write as _;
use std::ops::Range;
use std::sync::Arc;

impl Snapshot {
    /// Add missing story references to an existing or implicit section.
    /// The returned range and replacement refer to this main document.
    ///
    /// # Errors
    /// Refuses a stale layout or a section without a proven source range.
    pub fn section_with_inherited_stories(
        &self,
        layout: &layout::Snapshot,
        index: usize,
        missing: &[(Role, &Reference)],
    ) -> Result<(Range<usize>, Vec<u8>)> {
        if !Arc::ptr_eq(&self.shared_xml()?, &layout.shared_xml()) {
            return Err(Error::PatchConflict);
        }
        let w = self.word_namespace();
        let r = relationships_namespace(w == STRICT_WORD_NAMESPACE);
        let mut markup = String::new();
        for &(role, reference) in missing {
            write!(
                markup,
                r#"<w:{} xmlns:w="{w}" xmlns:r="{r}" w:type="{}" r:id="{}"/>"#,
                local_of(role),
                reference.kind.to_xml(),
                escape(&reference.relationship_id),
            )
            .map_err(|_| Error::SemanticPrecondition)?;
        }
        if layout
            .section(index)
            .is_some_and(|s| s.ownership() == Ownership::Implicit)
        {
            let at = self.body_content_end();
            return Ok((
                at..at,
                format!(r#"<w:sectPr xmlns:w="{w}">{markup}</w:sectPr>"#).into_bytes(),
            ));
        }
        let span = layout
            .inventory()
            .source_span(index)
            .ok_or(Error::Refused {
                position: index,
                reason: crate::document::Refusal::BlockNotFound,
            })?;
        let (start, end) = span.range();
        let xml = &self.xml_bytes()[start..end];
        let tree = crate::part_scan::scan(xml, 1)?;
        Ok((start..end, insert_reference(xml, &tree, markup.as_bytes())?))
    }
}
