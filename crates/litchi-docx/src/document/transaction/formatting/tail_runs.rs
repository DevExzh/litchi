//! Runs added to the last paragraph of a consecutive append.

use std::sync::Arc;

use litchi_core::Position;

use crate::document::LimitKind;

use super::super::{MAX_DOCUMENT_DEPTH, MAX_DOCUMENT_NODES, MAX_DOCUMENT_XML_BYTES};
use super::{
    AppendBound, Edit, Error, NewRun, Operation, ParagraphTail, Result, invalid, opened,
    run_markup, spliced,
};

impl ParagraphTail {
    /// Append `run` to the last pushed paragraph and return its position
    /// among the paragraph's direct runs. The run joins that paragraph's
    /// operation, with the bytes a separate run insertion would write.
    /// `Ok(None)` stages nothing, as in [`Self::push`].
    pub(crate) fn push_run(
        &mut self,
        edit: &mut Edit,
        run: &NewRun,
        bound: Option<&mut AppendBound>,
    ) -> Result<Option<Position>> {
        let paragraph = edit
            .operations
            .len()
            .checked_sub(self.first_operation + 1)
            .map(|index| Position::new(self.first_paragraph + index))
            .ok_or(Error::SemanticPrecondition)?;
        // A body without a Word prefix has its paragraphs declare `w`.
        let prefix = self.prefix.as_deref().unwrap_or(b"w");
        let xml =
            run_markup(prefix, edit.projected.conformance, run).map_err(spliced(paragraph))?;
        let bound = match bound {
            Some(bound) => match bound.with(&xml) {
                Some(next) => Some((bound, next)),
                None => return Ok(None),
            },
            None => None,
        };
        let Some(Operation::InsertParagraphFragment { xml: fragment, .. }) = edit.operations.last()
        else {
            return Err(Error::SemanticPrecondition);
        };
        // Only an empty element lacks the end tag a run goes before.
        let end_tag = if prefix.is_empty() {
            b"</p>".len()
        } else {
            b"</:p>".len() + prefix.len()
        };
        let empty = fragment.ends_with(b"/>") && self.runs == 0;
        let added = xml.len() + if empty { end_tag - 1 } else { 0 };
        let text_bytes = edit.checked_text_total(added)?;
        let bytes = self.bytes.saturating_add(added);
        let size = edit.projected.xml_bytes().len().saturating_add(bytes);
        if size > MAX_DOCUMENT_XML_BYTES {
            return Err(Error::Limit {
                kind: LimitKind::ProjectedXmlBytes,
                observed: size,
                maximum: MAX_DOCUMENT_XML_BYTES,
            });
        }
        edit.admit_snapshot_xml(size)?;
        let shape = super::super::body_child_shape(&xml)
            .ok_or_else(|| invalid("invalid authored run fragment"))?;
        // Below the document, the body and the paragraph.
        if shape.max_depth + 3 > MAX_DOCUMENT_DEPTH {
            return Err(Error::Limit {
                kind: LimitKind::XmlDepth,
                maximum: MAX_DOCUMENT_DEPTH,
                observed: MAX_DOCUMENT_DEPTH + 1,
            });
        }
        let nodes = self.nodes + shape.nodes;
        if edit.projected.elements + nodes > MAX_DOCUMENT_NODES {
            return Err(Error::Limit {
                kind: LimitKind::XmlElements,
                maximum: MAX_DOCUMENT_NODES,
                observed: MAX_DOCUMENT_NODES + 1,
            });
        }
        let Some(Operation::InsertParagraphFragment { xml: fragment, .. }) =
            edit.operations.last_mut()
        else {
            return Err(Error::SemanticPrecondition);
        };
        let fragment = Arc::make_mut(fragment);
        fragment
            .try_reserve(added)
            .map_err(|source| crate::Error::Allocation {
                resource: "document transaction XML",
                source,
            })?;
        if empty {
            let mut open = opened(fragment)?;
            open.extend_from_slice(b"</");
            open.extend_from_slice(prefix);
            if !prefix.is_empty() {
                open.push(b':');
            }
            open.extend_from_slice(b"p>");
            *fragment = open;
        }
        let at = fragment
            .len()
            .checked_sub(end_tag)
            .filter(|at| fragment[*at..].starts_with(b"</"))
            .ok_or(Error::SemanticPrecondition)?;
        let close = fragment.split_off(at);
        fragment.extend_from_slice(&xml);
        fragment.extend_from_slice(&close);
        edit.replacement_text_bytes = text_bytes;
        self.bytes = bytes;
        self.nodes = nodes;
        let position = Position::new(self.runs);
        self.runs += 1;
        if let Some((bound, next)) = bound {
            *bound = next;
        }
        Ok(Some(position))
    }
}
