//! The markup of a paragraph's embedded objects of any program: insertion,
//! size, ProgID and content changes, and removal.
//!
//! An object is counted as [`crate::Paragraph::embedded_objects`] counts it.
//! The markup is the one of equation objects (see
//! [`super::equation_object`]), which are embedded objects too.

use std::ops::Range;
use std::sync::Arc;

use litchi_core::Position;

use super::equation_object::{ObjectMarkup, ole_object_tag, restyled};
use super::{Edit, ElementPath, Error, Refusal, Result, locate, not_found, refusal};
use crate::object::{EquationSpan, object_spans};
use crate::picture_spans::{attribute_named, with_attribute};

/// The decimals of a size in points, enough for whole EMUs.
pub(crate) const DECIMALS: usize = 5;

/// A change of an embedded object's markup; `None` keeps what is there.
#[derive(Default)]
pub(crate) struct EmbeddedRewrite<'a> {
    /// The shown width and height in points.
    pub(crate) size_pt: (Option<f64>, Option<f64>),
    pub(crate) prog_id: Option<&'a str>,
    /// The relationship of the embedded part.
    pub(crate) relationship: Option<&'a str>,
}

impl Edit {
    /// The paragraph at `paragraph` and its embedded object at `index`.
    pub(crate) fn embedded_object_span(
        &self,
        paragraph: &ElementPath,
        index: Position,
    ) -> Result<(Arc<Vec<u8>>, EquationSpan)> {
        if paragraph.steps().last().map(|step| step.local()) != Some(b"p".as_slice()) {
            return Err(not_found());
        }
        let located = locate(&self.projected, paragraph.steps())?;
        let before = self.element_bytes(located)?;
        let listed = crate::Paragraph::new(before.as_ref().clone())
            .embedded_objects()
            .map_err(Error::Document)?;
        // An object that only the reader of the whole document sees stands in
        // a compatibility branch.
        let missing = || {
            let name = b"AlternateContent";
            let branches = before.windows(name.len()).any(|part| part == name);
            refusal(if branches {
                Refusal::ComplexContent
            } else {
                Refusal::RunNotFound
            })
        };
        let id = listed.get(index.get()).ok_or_else(missing)?.ole_r_id();
        // The reader and the scan may see different objects in content that
        // stands for other content; the relationship names the object.
        let earlier = listed
            .iter()
            .take(index.get())
            .filter(|object| object.ole_r_id() == id)
            .count();
        let span = object_spans(&before, |span| {
            !span.prog_id.is_empty() || span.object_relationship_id.is_some()
        })
        .map_err(Error::Document)?
        .into_iter()
        .filter(|span| span.object_relationship_id.as_deref() == id)
        .nth(earlier)
        .ok_or_else(missing)?;
        if span.alternate {
            return Err(refusal(Refusal::ComplexContent));
        }
        Ok((before, span))
    }

    /// Insert a run holding the object `markup` into the paragraph at
    /// `paragraph`, before its direct run `at` (after its last child for
    /// `None`), and return the object's position among the paragraph's.
    #[inline(never)]
    pub(crate) fn insert_embedded_object_markup_at(
        &mut self,
        paragraph: &ElementPath,
        at: Option<Position>,
        markup: &ObjectMarkup<'_>,
    ) -> Result<Position> {
        self.insert_object_markup_at(paragraph, at, markup)?;
        let located = locate(&self.projected, paragraph.steps())?;
        let bytes = self.element_bytes(located)?;
        crate::Paragraph::new(bytes.as_ref().clone())
            .embedded_objects()
            .map_err(Error::Document)?
            .iter()
            .position(|object| object.ole_r_id() == Some(markup.object_relationship))
            .map(Position::new)
            .ok_or_else(|| super::invalid("the inserted object did not read back"))
    }

    /// Change the markup of the embedded object at `index` among the
    /// paragraph's, and return whether anything changed.
    #[inline(never)]
    pub(crate) fn rewrite_embedded_object_at(
        &mut self,
        paragraph: &ElementPath,
        index: Position,
        rewrite: &EmbeddedRewrite<'_>,
    ) -> Result<bool> {
        self.ensure_unmanaged("set_embedded_object_at")?;
        let (before, span) = self.embedded_object_span(paragraph, index)?;
        let unreadable = || super::invalid("the embedded object has an unreadable tag");
        let slice = |range: &Range<usize>| before.get(range.clone()).ok_or_else(unreadable);
        let mut edits: Vec<(Range<usize>, Vec<u8>)> = Vec::new();
        if rewrite.size_pt.0.is_some() || rewrite.size_pt.1.is_some() {
            // An object without a shape shows nothing to size.
            let range = span
                .shape_tag
                .as_ref()
                .ok_or_else(|| refusal(Refusal::ComplexContent))?;
            let style = restyled(
                span.style.as_deref().unwrap_or(""),
                rewrite.size_pt,
                DECIMALS,
            );
            edits.push((
                range.clone(),
                with_attribute(slice(range)?, "style", &style).ok_or_else(unreadable)?,
            ));
        }
        let range = ole_object_tag(&before, &span.object)?;
        let mut tag = slice(&range)?.to_vec();
        if let Some(prog_id) = rewrite.prog_id {
            tag = with_attribute(&tag, "ProgID", prog_id).ok_or_else(unreadable)?;
        }
        if let Some(relationship) = rewrite.relationship {
            let key = attribute_named(&tag, "id").ok_or_else(unreadable)?;
            tag = with_attribute(&tag, &key, relationship).ok_or_else(unreadable)?;
        }
        let range_start = range.start;
        edits.push((range, tag));
        if edits[0].0.start < range_start {
            edits.reverse();
        }
        let mut after = before.as_ref().clone();
        for (range, bytes) in edits {
            after.splice(range, bytes);
        }
        if after == *before {
            return Ok(false);
        }
        self.replace_element(paragraph, &before, &Arc::new(after))?;
        Ok(true)
    }

    /// Remove the embedded object at `index` among the paragraph's, as an
    /// equation object is removed.
    pub(crate) fn remove_embedded_object_at(
        &mut self,
        paragraph: &ElementPath,
        index: Position,
    ) -> Result<()> {
        self.ensure_unmanaged("remove_embedded_object_at")?;
        let (before, span) = self.embedded_object_span(paragraph, index)?;
        self.remove_object_span(paragraph, &before, &span)
    }
}
