//! Inserting a source-scoped paragraph with explicit formatting.
use super::{
    Commit, Error, Package, Slot, appearance, paragraph_segments, semantic_changes, verify,
};
use crate::edit::{self, paragraph_format::paragraph_start};
use std::borrow::Cow;

impl edit::Edit {
    /// Insert a formatted body paragraph as one source-bound edit.
    ///
    /// The new paragraph starts with default paragraph and character formatting.
    /// An empty paragraph can have layout but has no run to format.
    ///
    /// # Errors
    /// Returns an error for conflicting staged work, invalid input or limits,
    /// or if the source boundary or the resulting formatting cannot be verified.
    pub fn commit_formatted_paragraph(
        self,
        position: litchi_core::Position,
        text: &str,
        alignment: Option<crate::Alignment>,
        layout: edit::ParagraphLayoutPatch,
        run: edit::RunFormatPatch,
    ) -> Result<Commit, Error> {
        self.commit_styled_paragraph(
            position,
            text,
            &appearance::ParagraphAppearance {
                alignment,
                layout,
                ..Default::default()
            },
            run,
        )
    }

    /// Insert a paragraph with a style and explicit formatting overrides.
    ///
    /// # Errors
    /// Refuses invalid styles, unverified boundaries or incomplete readback.
    pub fn commit_styled_paragraph(
        self,
        position: litchi_core::Position,
        text: &str,
        properties: &appearance::ParagraphAppearance,
        run: edit::RunFormatPatch,
    ) -> Result<Commit, Error> {
        self.commit_sequence(position, text, properties, run, &[], None)
    }

    /// Insert a paragraph immediately before a top-level body table.
    ///
    /// # Errors
    /// Refuses a missing or ambiguous table and the same inputs as
    /// [Self::commit_styled_paragraph].
    pub fn commit_paragraph_before_table(
        self,
        table: litchi_core::Position,
        text: &str,
        properties: &appearance::ParagraphAppearance,
        run: edit::RunFormatPatch,
    ) -> Result<Commit, Error> {
        let (p, _) = self
            .source
            .table_replay_position(table.get())
            .ok_or_else(super::order::boundary)?;
        self.commit_sequence(
            litchi_core::Position::new(p),
            text,
            properties,
            run,
            &[],
            Some(table.get()),
        )
    }

    /// Append a sequence of paragraphs with numbering and plain text.
    ///
    /// # Errors
    /// Refuses ambiguous boundaries, embedded paragraph breaks, invalid
    /// numbering, edits beyond the configured limits and failed readback.
    pub fn append_numbered_paragraphs(
        self,
        items: &[(String, appearance::ParagraphAppearance)],
    ) -> Result<Commit, Error> {
        let ((text, properties), rest) = items.split_first().ok_or(Error::PatchConflict)?;
        let position = litchi_core::Position::new(self.source.paragraph_count());
        self.commit_sequence(
            position,
            text,
            properties,
            edit::RunFormatPatch::new(),
            rest,
            None,
        )
    }

    fn commit_sequence(
        mut self,
        position: litchi_core::Position,
        text: &str,
        properties: &appearance::ParagraphAppearance,
        run: edit::RunFormatPatch,
        rest: &[(String, appearance::ParagraphAppearance)],
        before_table: Option<usize>,
    ) -> Result<Commit, Error> {
        if self.framed() {
            return self.edit_frame(&mut |edit| {
                edit.commit_sequence(position, text, properties, run, rest, before_table)
            });
        }
        let alignment = properties.alignment;
        let layout = properties.layout;
        if !self.marks.is_empty() {
            return Err(Error::unsupported_operation(
                "formatted paragraph insertion requires a fresh edit",
            ));
        }
        self.insert_paragraph(position, text)?;
        self.ensure_operation_room_for(rest.len())?;
        for (i, (text, _)) in rest.iter().enumerate() {
            if text.contains('\n') {
                return Err(
                    Error::unsupported_source("a list item must be one paragraph").at_update(i + 1),
                );
            }
            self.charge_replacement(text.len().saturating_add(1))
                .map_err(|e| e.at_update(i + 1))?;
        }
        let mut run = run.resolved(&crate::types::Formatting::default());
        let source = self.source;
        edit::ensure_changed_publication_allowed(&source)?;
        let index = position.get();
        let count = source.paragraph_count();
        let (bytes, offset, terminate) = if let Some(table) = before_table {
            let (bytes, cut, anchors) = super::order::body_segments(&source)?;
            (bytes, cut.before_table(&anchors, table)?, false)
        } else if count == 0 {
            let bytes = source.source_bytes().ok_or(Error::unsupported_operation(
                "snapshot has no exact RTF source",
            ))?;
            let span =
                edit::ordinary_paragraph_body_source_span(bytes, source.text(), source.options())?;
            (Cow::Borrowed(bytes), span.start, false)
        } else {
            let (bytes, cut) = paragraph_segments(&source)?;
            match cut.ranges.get(index) {
                Some(range) => (bytes, range.start, false),
                None => (
                    bytes,
                    cut.blocks
                        .last()
                        .ok_or(Error::unsupported_source("missing final block"))?
                        .range
                        .end,
                    cut.unterminated_last,
                ),
            }
        };

        // RTF 1.9.1, Paragraph Formatting Properties. Scope both resets
        // and the paragraph mark so the following block inherits its old state.
        let mut group = edit::BoundedVec::new(source.limits().max_input_bytes());
        if terminate {
            group.append(br"\par")?;
        }
        let mut expected = None;
        let default = edit::paragraph_format::default_paragraph(&source);
        // A plain prefix buffered on an empty document uses the ordinary
        // body spelling until the first formatted paragraph terminates it.
        let mut prefix =
            count == 0 && !rest.is_empty() && !properties.has_appearance() && alignment.is_none();
        let after = if prefix {
            edit::ParagraphLayout::from_raw(&default)
        } else if properties.has_appearance() {
            group.append(br"{\pard\plain\uc1")?;
            let (p, base) = properties.apply(
                &source,
                &edit::paragraph_format::default_paragraph(&source),
                None,
            )?;
            appearance::write_controls(&mut group, &p, base.new, &source)?;
            let mut character = edit::run_format::plain(&source);
            base.new.apply_to(&mut character);
            run = run.resolved(&character);
            run.apply_to(&mut character);
            expected = Some((p, character));
            edit::ParagraphLayout::from_raw(&p)
        } else {
            paragraph_start(&mut group, &source, alignment, layout)?
        };
        // Keep the paragraph mark outside the run. In particular, a
        // superscript mark makes Writer apply the preceding alignment.
        if !prefix {
            group.append(b"{")?;
            group.append(&edit::encoded_run_format_controls(run, source.limits())?)?;
        }
        write_item(&mut group, text, prefix)?;
        // A leading Unicode control prevents the ordinary source scanner
        // from treating subsequent insertions as a literal body extension.
        prefix &= text.as_bytes().first().is_none_or(u8::is_ascii);
        let mut encoded = Vec::new();
        for (i, (text, patch)) in rest.iter().enumerate() {
            if !patch.has_appearance() && patch.alignment.is_none() {
                if prefix {
                    group.append(b" ")?;
                    write_item(&mut group, text, true)?;
                } else {
                    // Match an ordinary standalone insertion, including the
                    // scoped Unicode transport used in producer documents.
                    group.append(br"{\pard\plain ")?;
                    encoded.clear();
                    edit::destination_splice::encode_text(text, false, &mut encoded)?;
                    group.append(&encoded)?;
                    group.append(br"\par}")?;
                }
                continue;
            }
            prefix = false;
            let (p, base) = patch
                .apply(&source, &default, None)
                .map_err(|e| e.at_update(i + 1))?;
            if patch.has_appearance() {
                group.append(br"{\pard\plain\uc1")?;
                appearance::write_controls(&mut group, &p, base.new, &source)?;
            } else {
                paragraph_start(&mut group, &source, patch.alignment, patch.layout)?;
            }
            group.append(b"{")?;
            write_item(&mut group, text, false)?;
        }
        let output = edit::splice_body(&bytes, offset..offset, &group.bytes, source.limits())?;
        let snapshot = Package::from_bytes_with_options(&output, source.options())?;
        let mut order: Vec<_> = (0..count).map(Slot::Source).collect();
        order.insert(index, Slot::New(text));
        order.extend(rest.iter().map(|(text, _)| Slot::New(text)));
        let snapshot = if index < count {
            super::labels::after_structure(&source, snapshot, &order)?
        } else {
            snapshot
        };
        verify(&source, &snapshot, &order, None)?;
        if let Some(t) = before_table
            && snapshot.table_replay_position(t).map(|p| p.0) != Some(index + 1)
        {
            return Err(super::order::boundary());
        }
        let inserted = snapshot
            .body()
            .paragraphs()
            .nth(index)
            .ok_or(Error::unsupported_source("missing inserted paragraph"))?;
        if expected.is_some_and(|(p, character)| {
            *inserted.format().raw() != p || inserted.runs().any(|r| *r.format().raw() != character)
        }) || inserted.format().layout() != after
            || alignment.is_some_and(|a| a != inserted.format().alignment())
            || (!run.is_empty() && inserted.runs().next().is_none())
            || inserted
                .runs()
                .any(|r| edit::RunFormatPatch::from_format(r.format().raw(), run) != run)
        {
            return Err(Error::unsupported_source(
                "inserted paragraph formatting did not survive readback",
            ));
        }
        if !rest.is_empty() {
            for (i, ((_, patch), added)) in rest
                .iter()
                .zip(snapshot.body().paragraphs().skip(index + 1))
                .enumerate()
            {
                let (p, _) = patch.apply(&source, &default, None)?;
                if *added.format().raw() != p {
                    return Err(Error::unsupported_source(
                        "inserted RTF list properties failed readback",
                    )
                    .at_update(i + 1));
                }
            }
            return Ok(Commit::new(source, snapshot, rest.len() + 1, Vec::new()));
        }
        let delta = semantic_changes(&self.operations, &[]);
        Ok(Commit::new(source, snapshot, 1, delta))
    }
}

fn write_item(group: &mut edit::BoundedVec, text: &str, plain: bool) -> Result<(), Error> {
    edit::Writer::new(&mut *group)
        .shared()
        .write_text(text)
        .map_err(|error| group.map_io_error(error))?;
    group.append(if plain { br"\par" } else { br"}\par}" })
}
