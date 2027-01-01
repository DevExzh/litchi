//! Inline insertion for runs, hyperlinks and drawings.

use super::{
    Arc, Edit, ElementPath, Error, Position, Refusal, Result, bindings_at, buffer,
    element_children, inside_complex_field, locate, not_found, opened, refusal, staging_add,
};
use crate::document::RunAnchor;

impl From<Option<Position>> for RunAnchor {
    fn from(before: Option<Position>) -> Self {
        before.map_or(Self::End, Self::Before)
    }
}

impl super::Children {
    pub(super) fn inline_child(&self, at: RunAnchor) -> Result<usize> {
        match at {
            RunAnchor::End => Some(self.children.len()),
            RunAnchor::Before(run) if run.get() == self.count(b"r") => Some(self.children.len()),
            RunAnchor::Before(run) => self.index_of(b"r", run),
            RunAnchor::After(run) => self.index_of(b"r", run).map(|i| i + 1),
        }
        .ok_or_else(|| refusal(Refusal::RunNotFound))
    }
}

impl Edit {
    /// Insert exact markup beside a direct run and return the direct run index.
    pub(crate) fn insert_run_markup_at(
        &mut self,
        paragraph: &ElementPath,
        at: impl Into<RunAnchor>,
        markup: impl Fn(&[u8]) -> Result<Vec<u8>>,
    ) -> Result<Position> {
        self.insert_inline(paragraph, at.into(), b"r", markup)
    }

    /// Insert inline markup (a run or a hyperlink) into a paragraph or
    /// hyperlink beside its direct run, and return the position among the owner's direct `counted`
    /// children.
    pub(super) fn insert_inline(
        &mut self,
        owner: &ElementPath,
        at: RunAnchor,
        counted: &[u8],
        markup: impl Fn(&[u8]) -> Result<Vec<u8>>,
    ) -> Result<Position> {
        self.insert_inline_counted(owner, at, counted, false, markup)
            .map(|(position, _)| position)
    }

    /// As [`Self::insert_inline`]; with `images`, also return how many
    /// inline pictures of the owner precede the insertion point.
    pub(super) fn insert_inline_counted(
        &mut self,
        owner: &ElementPath,
        at: impl Into<RunAnchor>,
        counted: &[u8],
        images: bool,
        markup: impl Fn(&[u8]) -> Result<Vec<u8>>,
    ) -> Result<(Position, usize)> {
        self.splice_inline(owner, at.into(), counted, images, &markup)
    }

    // Keep the paragraph splice shared across drawing and run writers.
    #[inline(never)]
    fn splice_inline(
        &mut self,
        owner: &ElementPath,
        at: RunAnchor,
        counted: &[u8],
        images: bool,
        markup: &dyn Fn(&[u8]) -> Result<Vec<u8>>,
    ) -> Result<(Position, usize)> {
        let local = owner
            .steps()
            .last()
            .map(|step| step.local())
            .filter(|local| matches!(*local, b"p" | b"hyperlink"))
            .ok_or_else(not_found)?;
        let located = locate(&self.projected, owner.steps())?;
        let inherited = bindings_at(self.projected.xml_bytes(), located.start)?;
        let before = self.element_bytes(located)?;
        // An empty owner (`<w:p/>`) is opened first.
        let base = match super::super::root_tag(&before)? {
            (_, true) => {
                let mut open = opened(&before)?;
                open.extend_from_slice(b"</");
                open.extend_from_slice(super::super::tag_name(&before)?);
                open.push(b'>');
                open
            },
            (_, false) => before.to_vec(),
        };
        let layout = element_children(&base, local, &inherited)?;
        let child = layout.inline_child(at)?;
        let offset = layout
            .insertion_offset(child)
            .ok_or_else(|| refusal(Refusal::RunNotFound))?;
        if local == b"p" && inside_complex_field(&base, offset, &inherited).map_err(refusal)? {
            return Err(refusal(Refusal::FieldInterior));
        }
        let prefix = layout.prefix.clone().unwrap_or_default();
        let xml = markup(&prefix)?;
        let mut after = buffer(staging_add(base.len(), xml.len())?)?;
        after.extend_from_slice(&base[..offset]);
        after.extend_from_slice(&xml);
        after.extend_from_slice(&base[offset..]);
        let position = layout.count_before(counted, child);
        let preceding = if images {
            crate::image::parse_inline_images(&base[..offset])
                .map_err(Error::Document)?
                .len()
        } else {
            0
        };
        self.replace_element(owner, &before, &Arc::new(after))?;
        Ok((Position::new(position), preceding))
    }
}
impl<P: Clone> crate::document::Edit<P> {
    /// Append consecutive runs to one paragraph in a table cell with one
    /// native paragraph replacement.
    ///
    /// # Errors
    /// Returns a selection, field, markup or resource error without staging
    /// any run if the group cannot be inserted.
    pub fn append_cell_runs(
        &mut self,
        owner: &ElementPath,
        runs: &[super::NewRun],
    ) -> Result<Position> {
        use super::ElementStep::{Cell, CustomXml, Paragraph};
        let [parents @ .., Paragraph(_)] = owner.steps() else {
            return Err(not_found());
        };
        // Custom XML appears only on the physical path. The enclosing cell
        // still owns the visible paragraph and the entire append group.
        let parent = parents.iter().rfind(|step| !matches!(step, CustomXml(_)));
        if runs.is_empty() || !matches!(parent, Some(Cell(_))) {
            return Err(not_found());
        }
        let edit = self.inner_mut()?;
        edit.ensure_unmanaged("insert_run_at")?;
        let conformance = edit.projected.conformance;
        let max = super::super::super::MAX_REPLACEMENT_TEXT_BYTES;
        edit.insert_inline(owner, RunAnchor::End, b"r", |prefix| {
            let mut xml = Vec::new();
            for run in runs {
                let bytes = super::run_markup(prefix, conformance, run)
                    .map_err(super::spliced(Position::new(0)))?;
                if xml.len().saturating_add(bytes.len()) > max {
                    return Err(Error::Limit {
                        kind: crate::document::LimitKind::ReplacementTextBytes,
                        maximum: max,
                        observed: xml.len() + bytes.len(),
                    });
                }
                xml.extend_from_slice(&bytes);
            }
            Ok(xml)
        })
    }
}
