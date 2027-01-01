//! Source positions for structural edits inside paragraphs. The visible
//! ordinal is resolved by the same parser that builds the run selection,
//! over the exact XML that will be spliced.

use super::super::{RunAnchor, refused};
use super::{
    ElementPath, ElementStep, NewRun, Position, Refusal, Removal, Result, Snapshot, bindings_at,
    container_children, inside_complex_field, invalid, not_found, paragraph_dependencies,
    run_dependencies, run_markup, spliced,
};
use std::ops::Range;

impl Snapshot {
    /// The paragraph starting at a body insertion boundary, when present.
    /// A closing marker just inside that paragraph precedes a paste there.
    ///
    /// # Errors
    /// Returns an error for an invalid anchor or body.
    #[doc(hidden)]
    pub fn paste_boundary(
        &self,
        anchor: super::BodyAnchor,
    ) -> Result<Option<(Range<usize>, Position)>> {
        let body = super::super::body_of_snapshot(self)?;
        Ok(body.children.get(body.resolve(anchor)?).and_then(|child| {
            if let super::super::ChildKind::Paragraph(index) = child.kind {
                Some((child.start..child.end, Position::new(index)))
            } else {
                None
            }
        }))
    }

    /// The range family and opening flag used by structural edits.
    #[doc(hidden)]
    #[must_use]
    pub fn range_marker(local: &[u8]) -> Option<(&'static str, bool)> {
        super::super::range_marker(local)
    }

    /// Direct run positions of pictures, charts or embedded objects, as
    /// addressed by the paragraph reader. A nested run has no direct slot.
    ///
    /// # Errors
    /// Returns an error for an unknown object kind or a malformed paragraph.
    #[doc(hidden)]
    pub fn drawing_runs(
        &self,
        paragraph: &ElementPath,
        kind: &str,
    ) -> Result<Vec<Option<Position>>> {
        let range = self.element_range(paragraph)?;
        let bytes = &self.xml_bytes()[range.clone()];
        let (children, _) = container_children(self, paragraph)?;
        let mut runs = children
            .children
            .iter()
            .filter(|c| c.2.as_deref() == Some(b"r"))
            .enumerate()
            .peekable();
        let mut slots = Vec::new();
        let mut record = |span: Option<Range<usize>>| {
            slots.push(span.and_then(|s| {
                let start = range.start + s.start;
                while runs.next_if(|(_, c)| c.0 < start).is_some() {}
                let (i, c) = runs.peek()?;
                (c.0 == start && c.1 == range.start + s.end).then(|| Position::new(*i))
            }));
        };
        match kind {
            "picture" => {
                for p in
                    crate::chart::inline::active_pictures(self.xml_bytes(), range.start, bytes)?
                {
                    record(p.sole_run);
                }
            },
            "chart" => {
                for c in crate::chart::inline::active_charts(self.xml_bytes(), range.start, bytes)?
                {
                    record(c.sole_run);
                }
            },
            "ole" => {
                for o in crate::object::object_spans(bytes, |o| {
                    !o.prog_id.is_empty() || o.object_relationship_id.is_some()
                })? {
                    record(o.run.filter(|_| o.sole && !o.alternate));
                }
            },
            _ => return Err(not_found()),
        }
        Ok(slots)
    }

    /// Resolve both ends of a copy in the original main story. The returned
    /// position counts direct children of the copied kind before insertion.
    /// The flags indicate adjacent tables to the left and right of the slot.
    ///
    /// # Errors
    /// Refuses a missing element, incompatible parent or split field.
    pub fn copy_slot(
        &self,
        path: &ElementPath,
        parent: &ElementPath,
        anchor: super::ElementAnchor,
    ) -> Result<(Range<usize>, usize, Position, [bool; 2])> {
        let (_, step) = path.split_last().ok_or_else(not_found)?;
        let range = self.copy_range(path)?;
        let (offset, position, adjacent) = self.paste_slot(step, parent, anchor)?;
        Ok((range, offset, position, adjacent))
    }

    /// Resolve the source of a copy before editing either story.
    ///
    /// # Errors
    /// Refuses a missing source or an open field.
    #[doc(hidden)]
    pub fn copy_range(&self, path: &ElementPath) -> Result<Range<usize>> {
        let step = path.steps().last().ok_or_else(not_found)?;
        let range = self.element_range(path)?;
        self.check_field_boundary(step.position(), range.start)?;
        Ok(range)
    }

    /// Resolve a whole block leaving this story and check whether a
    /// paragraph must remain to keep a cell, control or story usable.
    ///
    /// # Errors
    /// Refuses partial ranges, section breaks or an invalid block.
    #[doc(hidden)]
    pub fn cut_slot(
        &self,
        path: &ElementPath,
        table: bool,
    ) -> Result<(Range<usize>, [bool; 2], usize)> {
        let (parent, step) = path.split_last().ok_or_else(not_found)?;
        let range = self.copy_range(path)?;
        paragraph_dependencies(
            &self.xml_bytes()[range.clone()],
            &bindings_at(self.xml_bytes(), range.start)?,
        )
        .refuse(Removal::Move)
        .map_err(refused(step.position()))?;
        let (children, _) = container_children(self, &parent)?;
        let child = children
            .index_of(step.local(), step.position())
            .ok_or_else(not_found)?;
        let before = children.children[..child].iter().rev().find_map(|c| {
            c.2.as_deref()
                .filter(|k| matches!(*k, b"p" | b"tbl" | b"sdt" | b"customXml"))
        });
        let after = children.children[child + 1..].iter().find_map(|c| {
            c.2.as_deref()
                .filter(|k| matches!(*k, b"p" | b"tbl" | b"sdt" | b"customXml"))
        });
        let last_in_cell =
            after.is_none() && super::cell_end::closes_cell(self, &parent, child + 1)?;
        let keep = before.is_none() && after.is_none()
            || last_in_cell && before != Some(b"p")
            || before == Some(b"tbl") && after == Some(b"tbl");
        let edges = if table {
            [
                before == Some(b"tbl"),
                after == Some(b"tbl") || last_in_cell,
            ]
        } else {
            [keep, false]
        };
        Ok((range, edges, child))
    }

    /// Position of the number run in a standalone replacement paragraph.
    ///
    /// # Errors
    /// Refuses a paragraph without a direct insertion point.
    #[doc(hidden)]
    pub fn note_label_offset(paragraph: &[u8]) -> Result<usize> {
        let p = super::element_children(paragraph, b"p", &[])?;
        Ok(match p.children.first() {
            Some((_, end, Some(k))) if k == b"pPr" => *end,
            Some((start, ..)) => *start,
            None => p.close_start,
        })
    }

    /// The number at the start of a note stays when its text is cut.
    /// Return the range of its run relative to the paragraph.
    ///
    /// # Errors
    /// Refuses a number sharing its run with editable content.
    #[doc(hidden)]
    pub fn note_label(&self, path: &ElementPath) -> Result<Option<Range<usize>>> {
        let span = self.element_range(path)?;
        let xml = self.xml_bytes();
        let labels: &[&[u8]] = &[b"footnoteRef", b"endnoteRef"];
        if !crate::part_scan::holds_any(&xml[span.clone()], labels)? {
            return Ok(None);
        }
        let (paragraph, _) = container_children(self, path)?;
        let Some((start, end, Some(name))) = paragraph
            .children
            .iter()
            .find(|c| c.2.as_deref() != Some(b"pPr"))
        else {
            return Err(super::refusal(Refusal::ComplexContent));
        };
        if name != b"r" {
            return Err(super::refusal(Refusal::ComplexContent));
        }
        let run = super::element_children(&xml[*start..*end], b"r", &bindings_at(xml, *start)?)?;
        let mut children = run
            .children
            .iter()
            .filter(|c| c.2.as_deref() != Some(b"rPr"));
        if !children
            .next()
            .and_then(|c| c.2.as_deref())
            .is_some_and(|k| labels.contains(&k))
            || children.next().is_some()
        {
            return Err(super::refusal(Refusal::ComplexContent));
        }
        Ok(Some(start - span.start..end - span.start))
    }

    /// Resolve the insertion offset, sibling ordinal and table separators
    /// in the receiving story.
    ///
    /// # Errors
    /// Refuses incompatible parents, invalid anchors and split fields.
    #[doc(hidden)]
    pub fn paste_slot(
        &self,
        step: ElementStep,
        parent: &ElementPath,
        anchor: super::ElementAnchor,
    ) -> Result<(usize, Position, [bool; 2])> {
        let (children, local) = container_children(self, parent)?;
        if !step.fits(local) {
            return Err(not_found());
        }
        let child = match (step, anchor) {
            (ElementStep::Row(_), super::ElementAnchor::Before(ElementStep::Row(row))) => {
                self.row_boundary(parent, &children, row)?
            },
            _ => super::child_index(&children, local, anchor)?,
        };
        let offset = children.insertion_offset(child).ok_or_else(not_found)?;
        self.check_field_boundary(step.position(), offset)?;
        let mut adjacent = [false; 2];
        if matches!(step, ElementStep::Table(_)) {
            let (before, after) = children.children.split_at(child);
            adjacent = [
                before.iter().rev().find_map(|c| c.2.as_deref()) == Some(b"tbl"),
                after.iter().find_map(|c| c.2.as_deref()) == Some(b"tbl")
                    || super::cell_end::closes_cell(self, parent, child)?,
            ];
        }
        Ok((
            offset,
            Position::new(children.count_before(step.local(), child)),
            adjacent,
        ))
    }

    // The reader counts rows inside a wrapper, while the splice must fall
    // between direct table children. Never split a group to reach its interior.
    fn row_boundary(
        &self,
        parent: &ElementPath,
        children: &super::Children,
        row: Position,
    ) -> Result<usize> {
        let table = self.element_range(parent)?;
        let mut remaining = row.get();
        let mut previous = None;
        let mut selected = None;
        crate::namespace::scan_word_element_ranges_with_context_until(
            &self.xml_bytes()[table.clone()],
            &bindings_at(self.xml_bytes(), table.start)?,
            &[b"tr"],
            |_| false,
            |_, start, _, _| {
                let offset = table.start + start as usize;
                if remaining == 0 {
                    selected = Some(offset);
                    return Ok(std::ops::ControlFlow::Break(()));
                }
                previous = Some(offset);
                remaining -= 1;
                Ok(std::ops::ControlFlow::Continue(()))
            },
        )?;
        let offset = selected.ok_or_else(not_found)?;
        let (index, (start, _, _)) = children
            .children
            .iter()
            .enumerate()
            .find(|(_, (a, b, _))| (*a..*b).contains(&offset))
            .ok_or_else(not_found)?;
        if previous.is_some_and(|p| p >= *start) {
            return Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "copy table row",
                "choose the first row of the group or insert after the group to keep its wrapper intact",
            ).into());
        }
        Ok(index)
    }

    /// The exact source range of a movable paragraph, or of one addressable
    /// run in it. The run position counts visible runs across inline wrappers.
    ///
    /// # Errors
    /// Refuses unproven owners, field interiors and fragments with dependencies
    /// that cannot travel with them. The caller must preserve inherited namespaces.
    pub fn movable_range(
        &self,
        paragraph: &ElementPath,
        run: Option<Position>,
    ) -> Result<Range<usize>> {
        let Some(&ElementStep::Paragraph(position)) = paragraph.steps().last() else {
            return Err(not_found());
        };
        let refusal = refused(position);
        let xml = self.xml_bytes();
        let Some(ordinal) = run else {
            let range = self.element_range(paragraph)?;
            self.check_field_boundary(position, range.start)?;
            let inherited = bindings_at(xml, range.start)?;
            paragraph_dependencies(&xml[range.clone()], &inherited)
                .refuse(Removal::Move)
                .map_err(refusal)?;
            return Ok(range);
        };
        let (start, view) = self.raw_paragraph(paragraph)?;
        let (run, _) = view
            .structural_run(ordinal, None)
            .map_err(super::Error::Document)?
            .ok_or_else(|| refusal(Refusal::ComplexContent))?;
        let span = start + run.start..start + run.end;
        self.check_field_boundary(position, span.start)?;
        run_dependencies(&xml[span.clone()], &bindings_at(xml, span.start)?).map_err(refusal)?;
        Ok(span)
    }

    fn raw_paragraph(&self, path: &ElementPath) -> Result<(usize, crate::Paragraph)> {
        let range = self.element_range(path)?;
        let inherited = bindings_at(self.xml_bytes(), range.start)?;
        let view = crate::Paragraph::from_arc_range_with_context(
            self.shared_xml()?,
            u32::try_from(range.start).map_err(|_| invalid("paragraph offset overflow"))?,
            u32::try_from(range.len()).map_err(|_| invalid("paragraph length overflow"))?,
            inherited.into(),
        );
        Ok((range.start, view))
    }

    pub(super) fn check_field_boundary(&self, position: Position, at: usize) -> Result<()> {
        let xml = self.xml_bytes();
        if xml.windows(b"fldChar".len()).any(|part| part == b"fldChar")
            && inside_complex_field(xml, at, &[]).map_err(refused(position))?
        {
            return Err(refused(position)(Refusal::FieldInterior));
        }
        Ok(())
    }

    /// Check that all matched runs are consecutive direct children of one
    /// paragraph. Count the preceding controls at that same insertion point.
    ///
    /// # Errors
    /// Refuses fields and non-text children that a new control could hide.
    #[doc(hidden)]
    pub fn inline_control_position(
        &self,
        paragraph: &ElementPath,
        runs: &[(Range<usize>, Vec<u8>)],
    ) -> Result<Position> {
        let Some(&ElementStep::Paragraph(position)) = paragraph.steps().last() else {
            return Err(not_found());
        };
        let first = runs.first().ok_or_else(not_found)?.0.start;
        self.check_field_boundary(position, first)?;
        let xml = self.xml_bytes();
        let p = self.element_range(paragraph)?;
        let scope = bindings_at(xml, p.start)?;
        if scope.iter().any(|(name, uri)| {
            name.as_deref() == Some(b"w") && uri != self.word_namespace().as_bytes()
        }) {
            return Err(refused(position)(Refusal::NamespaceBinding));
        }
        let layout = super::element_children(&xml[p.clone()], b"p", &scope)?;
        let index = layout
            .children
            .partition_point(|child| p.start + child.0 < first);
        for (offset, (range, _)) in runs.iter().enumerate() {
            let Some((start, end, Some(local))) = layout.children.get(index + offset) else {
                return Err(refused(position)(Refusal::ComplexContent));
            };
            if local != b"r" || *range != (p.start + start..p.start + end) {
                return Err(refused(position)(Refusal::ComplexContent));
            }
            let run = &xml[range.clone()];
            let contents = super::element_children(run, b"r", &scope)?;
            for (i, (_, _, name)) in contents.children.iter().enumerate() {
                match name.as_deref() {
                    Some(b"rPr") if i == 0 => {
                        if run.windows(9).any(|s| s == b"rPrChange") {
                            return Err(refused(position)(Refusal::TrackedChange));
                        }
                    },
                    Some(b"t") => {},
                    _ => return Err(refused(position)(Refusal::ComplexContent)),
                }
            }
        }
        let count = if layout.count_before(b"customXml", index) > 0 {
            crate::document::blocks::BlockIndex::controls_before(
                &xml[p.clone()],
                &scope,
                first - p.start,
            )?
        } else {
            layout.count_before(b"sdt", index)
        };
        Ok(Position::new(count))
    }

    /// Resolve a hyperlink insertion to a direct child slot and its paragraph
    /// run ordinal. A wrapper counts as one child and retains all its runs.
    ///
    /// # Errors
    /// Refuses an unknown hyperlink, an out-of-range slot or a field interior.
    pub fn hyperlink_run_slot(
        &self,
        hyperlink: &ElementPath,
        index: Option<Position>,
    ) -> Result<(Option<Position>, Position)> {
        let Some((paragraph, ElementStep::Hyperlink(_))) = hyperlink.split_last() else {
            return Err(not_found());
        };
        let Some(&ElementStep::Paragraph(position)) = paragraph.steps().last() else {
            return Err(not_found());
        };
        let link = self.element_range(hyperlink)?;
        let (start, view) = self.raw_paragraph(&paragraph)?;
        let mut runs = view
            .addressable_run_starts()
            .map_err(super::Error::Document)?
            .map(|at| start + at)
            .take_while(|&at| at < link.end)
            .peekable();
        let mut ordinal = 0;
        if let Some(index) = index {
            let mut remaining = index.get();
            while runs.next_if(|&at| at < link.start).is_some() {
                ordinal += 1;
            }
            if runs.peek().is_some() {
                let (layout, _) = container_children(self, hyperlink)?;
                for (child, (at, end, _)) in layout.children.iter().enumerate() {
                    // Skip markers and unaddressable comment references.
                    if runs.peek().is_none_or(|&offset| offset >= *end) {
                        continue;
                    }
                    if remaining == 0 {
                        self.check_field_boundary(position, *at)?;
                        return Ok((Some(Position::new(child)), Position::new(ordinal)));
                    }
                    while runs.next_if(|&offset| offset < *end).is_some() {
                        ordinal += 1;
                    }
                    remaining -= 1;
                }
            }
            if remaining != 0 {
                return Err(refused(position)(Refusal::RunNotFound));
            }
        }
        self.check_field_boundary(position, link.end)?;
        Ok((None, Position::new(ordinal + runs.count())))
    }

    /// The insertion offset and visible position on either side of an
    /// addressable run, leaving the anchor itself in place.
    ///
    /// # Errors
    /// Refuses ambiguous wrappers or an insertion that cuts a complex field.
    pub fn adjacent_run_slot(
        &self,
        paragraph: &ElementPath,
        anchor: RunAnchor,
    ) -> Result<(usize, Position)> {
        self.relative_slot(paragraph, anchor, false)
    }

    /// The visible ordinal of the run containing an embedded equation.
    /// A shared run or alternate branch has no unambiguous insertion edge.
    ///
    /// # Errors
    /// Returns an error for a missing paragraph or unreadable markup.
    #[doc(hidden)]
    pub fn equation_object_run(
        &self,
        paragraph: &ElementPath,
        index: Position,
        expected: &crate::object::EquationObject,
    ) -> Result<Option<Position>> {
        let (_, view) = self.raw_paragraph(paragraph)?;
        let spans = crate::object::equation_spans(view.xml_bytes())?;
        let Some(run) = spans
            .get(index.get())
            .filter(|span| span.sole && !span.alternate && span.object() == *expected)
            .and_then(|span| span.run.as_ref())
        else {
            return Ok(None);
        };
        Ok(view
            .addressable_run_starts()?
            .position(|at| at == run.start)
            .map(Position::new))
    }

    /// Locate a new run immediately before a visible run, within the
    /// same tracked insertion, smart tag, custom XML or hyperlink.
    ///
    /// # Errors
    /// As for [`Self::adjacent_run_slot`].
    pub fn before_paragraph_run(
        &self,
        paragraph: &ElementPath,
        run: Position,
    ) -> Result<(usize, Position)> {
        self.relative_slot(paragraph, RunAnchor::Before(run), true)
    }

    /// Locate an insertion under a paragraph after a visible run. The last
    /// run of a hyperlink anchors the insertion outside the link.
    ///
    /// # Errors
    /// As for [`Self::adjacent_run_slot`].
    pub fn after_paragraph_run(
        &self,
        paragraph: &ElementPath,
        run: Position,
    ) -> Result<(usize, Position)> {
        self.relative_slot(paragraph, RunAnchor::After(run), true)
    }

    fn relative_slot(
        &self,
        paragraph: &ElementPath,
        anchor: RunAnchor,
        inserting: bool,
    ) -> Result<(usize, Position)> {
        let Some(&ElementStep::Paragraph(owner)) = paragraph.steps().last() else {
            return Err(not_found());
        };
        let (start, view) = self.raw_paragraph(paragraph)?;
        let (RunAnchor::Before(ordinal) | RunAnchor::After(ordinal)) = anchor else {
            return Err(not_found());
        };
        let (span, after) = view
            .structural_run(ordinal, inserting.then_some(anchor))
            .map_err(super::Error::Document)?
            .ok_or_else(|| refused(owner)(Refusal::ComplexContent))?;
        let (at, position) = if matches!(anchor, RunAnchor::After(_)) {
            (start + span.end, after)
        } else {
            (start + span.start, ordinal)
        };
        self.check_field_boundary(owner, at)?;
        Ok((at, position))
    }

    /// Encode a run with its own Word namespace for insertion in any inline scope.
    ///
    /// # Errors
    /// Returns the same text and formatting errors as a direct run insertion.
    pub fn standalone_run(&self, run: &NewRun) -> Result<Vec<u8>> {
        run_markup(&[], self.conformance, run).map_err(spliced(Position::new(0)))
    }
}

impl<P: Clone> crate::document::Edit<P> {
    /// Insert at a direct body run boundary, keeping intervening wrappers
    /// on the far side of an `After` anchor.
    ///
    /// # Errors
    /// Returns the position, field and formatting errors of [`Self::insert_run`].
    #[doc(hidden)]
    pub fn insert_anchored_run(
        &mut self,
        paragraph: Position,
        anchor: RunAnchor,
        run: &NewRun,
    ) -> Result<Position> {
        self.inner_mut()?
            .insert_anchored_run(paragraph, anchor, run)
    }

    /// Insert a run on either side of a direct run of a nested paragraph.
    ///
    /// # Errors
    /// Returns the same errors as [`Self::insert_run_at`].
    #[doc(hidden)]
    pub fn insert_anchored_run_at(
        &mut self,
        paragraph: &ElementPath,
        anchor: RunAnchor,
        run: &NewRun,
    ) -> Result<Position> {
        self.inner_mut()?
            .insert_anchored_run_at(paragraph, anchor, run)
    }

    /// Insert a run at a hyperlink child boundary, returning its position
    /// among the paragraph's addressable runs.
    ///
    /// # Errors
    /// Returns an invalid position, field boundary, markup or resource error.
    pub fn insert_hyperlink_run(
        &mut self,
        hyperlink: &ElementPath,
        index: Option<Position>,
        run: &NewRun,
    ) -> Result<Position> {
        let edit = self.inner_mut()?;
        let (at, ordinal) = edit.projected.hyperlink_run_slot(hyperlink, index)?;
        if let Some(child) = at {
            let xml = edit.projected.standalone_run(run)?;
            edit.insert_element(hyperlink, child, &std::sync::Arc::new(xml))?;
        } else {
            edit.insert_run_at(hyperlink, None, run)?;
        }
        Ok(ordinal)
    }
}
