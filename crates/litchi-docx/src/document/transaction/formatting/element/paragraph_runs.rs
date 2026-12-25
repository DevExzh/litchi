//! Bulk formatting of paragraphs and their runs.

use std::sync::Arc;

use super::{Conformance, Edit, ElementPath, Operation, Result, properties, spliced};
use litchi_core::Position;

use super::super::super::{ParagraphSplice, SplicePolicy, replace_ranges};

impl Edit {
    /// Format runs in ordered direct body paragraphs with one XML reconstruction.
    ///
    /// # Errors
    /// Refuses repeated or unordered positions, or any unsupported paragraph.
    pub fn format_body_paragraph_runs(
        &mut self,
        positions: &[Position],
        paragraph: &mut dyn FnMut(&mut properties::Paragraph),
        run: &mut dyn FnMut(&mut properties::Run),
    ) -> Result<&mut Self> {
        self.ensure_unmanaged("format_body_paragraph_runs")?;
        if positions
            .windows(2)
            .any(|pair| pair[0].get() >= pair[1].get())
        {
            return Err(super::invalid(
                "paragraph positions must be strictly increasing",
            ));
        }
        let mut candidate = self.try_clone()?;
        let mut ranges = Vec::new();
        for &position in positions {
            let (start, end) = self.paragraph_bounds(position)?;
            let before = &self.projected.xml_bytes()[start..end];
            let inherited = &self.projected.paragraph_namespaces[position.get()];
            let mode = properties::CellText::Write {
                part: self.projected.xml_bytes(),
                paragraph,
                run,
                strict: matches!(self.projected.conformance, Conformance::Strict),
                allow_equations: false,
            };
            if let Some(after) =
                properties::paragraph_runs(before, inherited, mode).map_err(spliced(position))?
            {
                candidate.reserve_operation()?;
                candidate.replacement_text_bytes = candidate.checked_text_total(after.len())?;
                candidate.operations.push(Operation::ReplaceElement {
                    path: ElementPath::new([super::ElementStep::Paragraph(position)]),
                    before: Arc::new(before.to_vec()),
                    after: Arc::new(after.clone()),
                });
                ranges.push((start, end, after));
            }
        }
        if !ranges.is_empty() {
            let xml = replace_ranges(self.projected.xml_bytes(), &ranges)?;
            let splices: Vec<_> = ranges
                .iter()
                .map(|(start, end, replacement)| ParagraphSplice {
                    start: *start,
                    end: *end,
                    replacement,
                })
                .collect();
            let projected = candidate.projected_with_splices_under(
                xml,
                &splices,
                SplicePolicy::BoundedGrowth,
            )?;
            candidate.stage_ranges(projected, &ranges);
            *self = candidate;
        }
        Ok(self)
    }

    /// Format every run in a paragraph, including runs inside hyperlinks.
    /// Existing paragraph marks mirror the change. Empty paragraphs use a mark for future text.
    ///
    /// # Errors
    /// Refuses unsupported wrappers, equations and unrepresentable changes.
    pub fn format_paragraph_runs_at(
        &mut self,
        path: &ElementPath,
        run: &mut dyn FnMut(&mut properties::Run),
    ) -> Result<&mut Self> {
        self.ensure_unmanaged("format_paragraph_runs")?;
        let mode = properties::CellText::Write {
            part: self.projected.xml_bytes(),
            paragraph: &mut |_| {},
            run,
            strict: matches!(self.projected.conformance, Conformance::Strict),
            allow_equations: false,
        };
        // The snapshot indexes the spans and scopes of body paragraphs.
        // Any other paragraph is located from the start of the document.
        if let Some(position) = path.body_paragraph() {
            let (start, end) = self.paragraph_bounds(position)?;
            let inherited = self.projected.paragraph_namespaces[position.get()].as_ref();
            let before = &self.projected.xml_bytes()[start..end];
            if let Some(after) =
                properties::paragraph_runs(before, inherited, mode).map_err(spliced(position))?
            {
                let operation = Operation::ReplaceElement {
                    path: path.clone(),
                    before: Arc::new(before.to_vec()),
                    after: Arc::new(after.clone()),
                };
                self.reserve_operation()?;
                self.replace_paragraph_bytes(position, &after, operation, after.len())?;
            }
            return Ok(self);
        }
        let (located, inherited) = self.element_with_scope(path, b"p")?;
        let before = self.element_bytes(located)?;
        if let Some(after) = properties::paragraph_runs(&before, &inherited, mode)
            .map_err(spliced(Position::new(0)))?
        {
            self.replace_element(path, &before, &Arc::new(after))?;
        }
        Ok(self)
    }
}

impl<P: Clone> crate::document::Edit<P> {
    /// Format the runs of several direct body paragraphs in document order.
    ///
    /// # Errors
    /// Refuses repeated or unordered positions, or any unsupported paragraph.
    pub fn format_body_paragraph_runs(
        &mut self,
        positions: &[Position],
        paragraph: &mut dyn FnMut(&mut properties::Paragraph),
        run: &mut dyn FnMut(&mut properties::Run),
    ) -> Result<&mut Self> {
        self.inner_mut()?
            .format_body_paragraph_runs(positions, paragraph, run)?;
        Ok(self)
    }

    /// Format the runs and existing mark of a paragraph, creating a mark for an empty paragraph.
    ///
    /// # Errors
    /// Refuses unsupported wrappers, equations and unrepresentable changes.
    pub fn format_paragraph_runs_at(
        &mut self,
        path: &ElementPath,
        run: &mut dyn FnMut(&mut properties::Run),
    ) -> Result<&mut Self> {
        self.inner_mut()?.format_paragraph_runs_at(path, run)?;
        Ok(self)
    }
}
