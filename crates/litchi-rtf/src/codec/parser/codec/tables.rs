use super::ceiling;
use super::{
    Cow, Destination, DrawingStoryCapture, NestedTableBuilder, Parser, resolve_preferred_width,
    resolve_row_geometry,
};

impl<'a> Parser<'a> {
    /// Only the hidden separator disappears. A deletion still goes
    /// through revision capture, even when its formatting is also hidden.
    pub(super) fn table_mark(&mut self, closed: bool) -> crate::Result<bool> {
        let state = self.current_state()?;
        // A deleted mark on its own before a row has no body path either.
        // Word can defer the row definition until after the last cell.
        if state.revision_type == Some(crate::RevisionType::Deletion)
            && (closed
                || (state.destination == Destination::DocumentBody
                    && !state.in_table
                    && state.table_nesting_level < 2
                    && self.body_text_len <= self.body_after_last_paragraph_break))
        {
            // Keep the first object in view across consecutive deleted marks.
            let object = self.paragraph_object();
            self.paragraph_events = object.unwrap_or(self.body_story_events.len());
            let marks = &mut self.text_provenance.deleted_table_marks;
            crate::error::try_reserve_one(marks, "deleted body paragraph marks")?;
            marks.push(crate::model::provenance::DeletedMark {
                token: self.pos,
                joins_object: object.is_some(),
            });
        } else if closed && state.formatting.hidden {
            if let Some(table) = self.text_provenance.table_starts.last_mut() {
                table.separator = Some(self.pos);
            }
            return Ok(true);
        }
        Ok(false)
    }

    /// A picture, note, field or equation adds no body text, but the
    /// reader counts it to the next visible paragraph. Its deleted mark
    /// must not separate the two.
    fn paragraph_object(&self) -> Option<usize> {
        use super::ParsedBodyStoryEvent as Parsed;
        use crate::BodyStoryEvent as Event;
        self.body_story_events
            .get(self.paragraph_events..)
            .unwrap_or_default()
            .iter()
            .position(|event| {
                matches!(
                    event,
                    Parsed::DirectPicture(_)
                        | Parsed::Resolved(
                            Event::Drawing(_)
                                | Event::Field(_)
                                | Event::Note(_)
                                | Event::Object(_)
                                | Event::PictureCompatibility(_)
                                | Event::FormFieldStart(_)
                                | Event::LegacyTextBox(_)
                                | Event::LegacyDrawing(_)
                                | Event::MathZone(_)
                        )
                )
            })
            .map(|index| self.paragraph_events + index)
    }

    /// A deleted mark immediately after a completed row can lack the
    /// paragraph reset that would normally end table membership. Do not
    /// reclassify a deletion inside a cell or the start of another row.
    pub(super) fn leave_row_for_deleted_mark(&mut self) -> crate::Result<()> {
        use super::{ControlWord as C, Token};
        use crate::model::provenance::RowMark;
        let state = self.current_state()?;
        if state.destination != Destination::DocumentBody || state.table_nesting_level >= 2 {
            return Ok(());
        }
        let previous = self
            .tokens
            .get(..self.pos)
            .unwrap_or_default()
            .iter()
            .rev()
            .find(|t| {
                !matches!(t, Token::OpenBrace | Token::CloseBrace)
                    && !matches!(t, Token::Text(s) if s.is_empty())
            });
        if !matches!(previous, Some(Token::Control(C::TableRow))) {
            return Ok(());
        }
        let mut rest = self.tokens.get(self.pos + 1..).unwrap_or_default().iter();
        while let Some(token) = rest.next() {
            match token {
                Token::Control(
                    C::RevisionAuthor(_)
                    | C::DeletedRevisionAuthor(_)
                    | C::RevisionDate(_)
                    | C::DeletedRevisionDate(_)
                    | C::InsertRsid(_),
                ) => {},
                Token::Text(s) if s.is_empty() => {},
                Token::Control(C::Par) => {
                    let mark = self.tokens.len() - rest.len() - 1;
                    // Word treats a deletion between rows as a cell mark.
                    // Inserting a reset there would split the grid in two.
                    let next = rest.find(|t| {
                        !matches!(t, Token::OpenBrace | Token::CloseBrace)
                            && !matches!(t, Token::Text(s) if s.is_empty())
                    });
                    let continues = match next {
                        None => false,
                        Some(Token::Control(C::Pard)) => rest
                            .take_while(|t| matches!(t, Token::Control(c) if !matches!(c, C::Par | C::Tab | C::Line | C::Unicode(_))))
                            .any(|t| matches!(t, Token::Control(C::InTable | C::TableRowDefaults))),
                        _ => true,
                    };
                    let position = if continues {
                        RowMark::Cell(mark)
                    } else {
                        self.apply_control_word(&C::Pard)?;
                        RowMark::Body(self.token_offset(self.pos))
                    };
                    let marks = &mut self.text_provenance.row_marks;
                    crate::error::try_reserve_one(marks, "deleted marks after rows")?;
                    marks.push(position);
                    break;
                },
                _ => break,
            }
        }
        Ok(())
    }

    /// A row definition may follow the first cell's text. Preserve the
    /// disjoint token so replacing the text cannot erase the definition.
    pub(super) fn leads_row(&self, closed: bool) -> bool {
        matches!(
            self.tokens.get(self.pos),
            Some(super::Token::Control(super::ControlWord::TableRowDefaults))
        ) && self.current_table.is_none()
            && (closed || self.body_text_len <= self.body_after_last_paragraph_break)
            && self.current_state().is_ok_and(|s| {
                s.destination == Destination::DocumentBody
                    && !s.in_table
                    && s.revision_type.is_none()
            })
    }

    pub(super) fn start_cell_text(&mut self, text: &[u8], closed: bool) -> crate::Result<()> {
        self.start_table_if_needed()?;
        self.append_table_text(text, 1)?;
        self.current_cell_text_tokens = None;
        if let Some(table) = self.text_provenance.table_starts.last_mut() {
            table.leading_text = Some(crate::model::provenance::LeadingText {
                token: self.pos - 1,
                end: self.pos,
                separates_tables: closed,
            });
        }
        Ok(())
    }

    fn preceding_body_paragraphs(&self) -> usize {
        self.body_paragraph_breaks
            + usize::from(self.body_text_len > self.body_after_last_paragraph_break)
    }

    // A deleted paragraph mark joins adjacent paragraphs, but cannot join
    // the text on opposite sides of a table. Keep a structural separator
    // and identify the deletion that owns the mark for Word conversion.
    fn separate_table(&mut self) -> crate::Result<()> {
        let Some((position, event)) = self.text_provenance.pending_deleted_mark.take() else {
            return Ok(());
        };
        if position == self.body_text_len
            && self.body_text_len > self.body_after_last_paragraph_break
            && let Some(last) = self.blocks.last()
        {
            let separator =
                super::StyleBlock::new(Cow::Borrowed("\n"), last.formatting, last.paragraph);
            self.body_boundaries.push(crate::story::Boundary::new(
                position,
                crate::text::Break::Paragraph,
            ));
            self.text_provenance.deleted_mark_ends.push(position);
            self.body_paragraph_breaks += 1;
            self.body_text_len += 1;
            self.body_after_last_paragraph_break = self.body_text_len;
            // Overlapping marks have no surviving revision on either
            // decision, but their table still needs a layout boundary.
            if let Some(index) =
                event.and_then(|id| self.revision_event_indices.get(id).copied().flatten())
                && self
                    .revisions
                    .get(index)
                    .is_some_and(|mark| mark.content.ends_with('\n'))
            {
                self.text_provenance.table_mark_revisions.push(index);
            }
            self.prepare_body_block_push()?;
            self.push_body_block(separator)?;
        }
        Ok(())
    }

    /// Start a table if not already started.
    pub(super) fn start_table_if_needed(&mut self) -> crate::Result<()> {
        let in_body = self
            .current_state()
            .is_ok_and(|s| s.destination == Destination::DocumentBody);
        if self.current_table.is_none() {
            if in_body && self.text_provenance.pending_deleted_mark.is_some() {
                self.separate_table()?;
            }
            let paragraphs = self.preceding_body_paragraphs();
            self.text_provenance
                .set_table_start(self.tables.len(), in_body.then_some(paragraphs));
            self.current_table = Some(super::super::super::table::Table::new());
        }
        if let Some(table) = self.text_provenance.table_starts.last_mut() {
            if !in_body {
                // A mixed grid cannot be replayed as one body table.
                table.body = None;
            } else if table.offset.is_none() {
                // A paragraph mark can still be buffered when the row starts.
                table.offset = Some(self.body_text_len.max(self.body_after_last_paragraph_break));
                self.body_story_events
                    .push(super::ParsedBodyStoryEvent::TableStart(self.tables.len()));
            }
        }
        if self.current_row.is_none() {
            self.current_row = Some(super::super::super::table::Row::new());
        }
        Ok(())
    }

    pub(super) fn ensure_nested_builder(
        &mut self,
        level: u8,
    ) -> crate::Result<&mut NestedTableBuilder<'a>> {
        ceiling::TABLE_NESTING_DEPTH.check(usize::from(level))?;
        if level < 2 {
            return Err(crate::Error::MalformedDocument(
                "RTF nested-table level is outside 2..=32".to_string(),
            ));
        }
        let index = usize::from(level - 2);
        // A cell can start with a table. In that case its parent has
        // no text to open the intermediate row before the deeper one.
        if self.nested_table_builders.is_empty() {
            self.start_table_if_needed()?;
        }
        while self.nested_table_builders.len() <= index {
            let next = self.nested_table_builders.len() as u8 + 2;
            let mut builder = NestedTableBuilder::new(next);
            builder.search_start = self.search_start();
            self.take_leading_pictures(&mut builder);
            self.nested_table_builders.push(builder);
        }
        self.nested_table_builders.get_mut(index).ok_or_else(|| {
            crate::Error::ParserError("RTF nested-table builder state is missing".to_string())
        })
    }

    pub(super) fn append_table_text(&mut self, text: &[u8], raw_level: u8) -> crate::Result<()> {
        if !text.is_empty()
            && !self.text_provenance.formatted_cell_text
            && self.current_state()?.formatting != Default::default()
        {
            self.text_provenance.formatted_cell_text = true;
        }
        let level = if raw_level >= 2 { raw_level } else { 1 };
        // Deleted text stays outside the range that a replacement may change.
        let deleted = self.current_state()?.revision_type == Some(crate::RevisionType::Deletion);
        if level == 1 && !deleted {
            self.observe_cell_text();
            self.record_cell_run(text);
        } else if !deleted {
            let (origin, end) = (self.text_origin, self.pos);
            super::provenance::extend(
                &mut self.ensure_nested_builder(level)?.text_tokens,
                origin,
                end,
            );
        }
        if self.text_provenance.search.is_some() {
            self.search_cell(level, text)?;
        }
        let frame = self.effective_cell_paragraph_frame()?;
        self.observe_cell_paragraph_frame(level, frame);
        // Ordinary table text has no revision side effects. Avoid cloning the
        // complete formatting/table state for every text token in that common
        // path; retain the full snapshot only when revision metadata needs it.
        if self.current_state()?.revision_type.is_none() {
            self.drain_nested_to(level)?;
            if level == 1 {
                self.current_cell_text.extend_from_slice(text);
            } else {
                self.ensure_nested_builder(level)?
                    .cell_text
                    .extend_from_slice(text);
            }
            // Keep the established validation order: the cell buffer is
            // updated before the parser validates the transport slice.
            let decoded = std::str::from_utf8(text).map_err(|_err| {
                crate::Error::MalformedDocument("invalid UTF-8 in table revision".to_string())
            })?;
            if self.text_provenance.tracking.is_some() {
                self.change_text(decoded);
            }
            return Ok(());
        }

        let state = self.prepare_revision_event()?;
        self.drain_nested_to(level)?;
        let start = if level == 1 {
            self.current_cell_text.len()
        } else {
            self.ensure_nested_builder(level)?.cell_text.len()
        };
        if state.revision_type == Some(super::super::super::annotation::RevisionType::Deletion) {
            let decoded = std::str::from_utf8(text).map_err(|_err| {
                crate::Error::MalformedDocument("invalid UTF-8 in table revision".to_string())
            })?;
            return self.append_revision_text(&state, decoded, start, start);
        }
        if level == 1 {
            self.current_cell_text.extend_from_slice(text);
        } else {
            self.ensure_nested_builder(level)?
                .cell_text
                .extend_from_slice(text);
        }
        let end = start
            .checked_add(text.len())
            .ok_or_else(|| ceiling::BODY_SIZE.exceeded(usize::MAX))?;
        let decoded = std::str::from_utf8(text).map_err(|_err| {
            crate::Error::MalformedDocument("invalid UTF-8 in table revision".to_string())
        })?;
        self.append_revision_text(&state, decoded, start, end)
    }

    fn observe_cell_paragraph_frame(&mut self, level: u8, frame: Option<crate::ParagraphFrame>) {
        if level == 1 {
            if self.current_cell_text.is_empty()
                || self.current_cell_text.len() == self.current_cell_paragraph_start
                || frame.is_some()
            {
                self.current_cell_paragraph_frame = frame;
            }
        } else if let Some(builder) = self.nested_table_builders.last_mut()
            && builder.level == level
            && (builder.cell_text.is_empty()
                || builder.cell_text.len() == builder.cell_paragraph_start
                || frame.is_some())
        {
            builder.cell_paragraph_frame = frame;
        }
    }

    pub(super) fn record_table_paragraph_break(&mut self, raw_level: u8) -> crate::Result<()> {
        let level = if raw_level >= 2 { raw_level } else { 1 };
        let frame = self.effective_cell_paragraph_frame()?.or(if level == 1 {
            self.current_cell_paragraph_frame
        } else {
            self.nested_table_builders
                .last()
                .filter(|builder| builder.level == level)
                .and_then(|builder| builder.cell_paragraph_frame)
        });
        if level == 1 {
            let end = self.current_cell_text.len();
            let start = self.current_cell_paragraph_start;
            crate::error::try_reserve_one(
                &mut self.current_cell_paragraphs,
                "table-cell paragraphs",
            )?;
            let format = self.record_cell_mark()?;
            self.current_cell_paragraphs
                .push(crate::CellParagraph::new(start, end, frame, true, format));
            self.current_cell_paragraph_start = end
                .checked_add(1)
                .ok_or_else(|| ceiling::BODY_SIZE.exceeded(usize::MAX))?;
            self.current_cell_paragraph_frame = None;
        } else {
            let format = crate::table::CellParagraphFormat::from(&self.current_state()?.paragraph);
            let builder = self.ensure_nested_builder(level)?;
            let end = builder.cell_text.len();
            let start = builder.cell_paragraph_start;
            crate::error::try_reserve_one(
                &mut builder.cell_paragraphs,
                "nested table-cell paragraphs",
            )?;
            builder
                .cell_paragraphs
                .push(crate::CellParagraph::new(start, end, frame, true, format));
            builder.cell_paragraph_start = end
                .checked_add(1)
                .ok_or_else(|| ceiling::BODY_SIZE.exceeded(usize::MAX))?;
            builder.cell_paragraph_frame = None;
        }
        Ok(())
    }

    fn finish_table_cell_paragraphs(&mut self) -> crate::Result<Vec<crate::CellParagraph>> {
        let frame = self
            .effective_cell_paragraph_frame()?
            .or(self.current_cell_paragraph_frame);
        let end = self.current_cell_text.len();
        if self.current_cell_paragraphs.is_empty() || self.current_cell_paragraph_start <= end {
            reserve_final_paragraph(&mut self.current_cell_paragraphs, "table-cell paragraphs")?;
            let format = self.record_cell_mark()?;
            self.current_cell_paragraphs.push(crate::CellParagraph::new(
                self.current_cell_paragraph_start,
                end,
                frame,
                false,
                format,
            ));
        }
        self.current_cell_paragraph_start = 0;
        self.current_cell_paragraph_frame = None;
        Ok(std::mem::take(&mut self.current_cell_paragraphs))
    }

    fn finish_nested_cell_paragraphs(
        &mut self,
        level: u8,
    ) -> crate::Result<Vec<crate::CellParagraph>> {
        let format = crate::table::CellParagraphFormat::from(&self.current_state()?.paragraph);
        let frame = self.effective_cell_paragraph_frame()?;
        let builder = self.ensure_nested_builder(level)?;
        let frame = frame.or(builder.cell_paragraph_frame);
        let end = builder.cell_text.len();
        if builder.cell_paragraphs.is_empty() || builder.cell_paragraph_start <= end {
            reserve_final_paragraph(&mut builder.cell_paragraphs, "nested table-cell paragraphs")?;
            builder.cell_paragraphs.push(crate::CellParagraph::new(
                builder.cell_paragraph_start,
                end,
                frame,
                false,
                format,
            ));
        }
        builder.cell_paragraph_start = 0;
        builder.cell_paragraph_frame = None;
        Ok(std::mem::take(&mut builder.cell_paragraphs))
    }

    fn effective_cell_paragraph_frame(&self) -> crate::Result<Option<crate::ParagraphFrame>> {
        let state = self.current_state()?;
        if let Some(frame) = state.paragraph.frame {
            return Ok(Some(frame));
        }
        if let Some(style_id) = state.paragraph.paragraph_style {
            let styles = self
                .base
                .map_or(&self.stylesheet, crate::raw::Tree::stylesheet);
            if let Some(frame) = styles
                .inheritance_chain(crate::StyleType::Paragraph, style_id)?
                .iter()
                .rev()
                .find_map(|style| style.paragraph.and_then(|paragraph| paragraph.frame))
            {
                return Ok(Some(frame));
            }
        }
        Ok(self
            .default_formatting
            .paragraph()
            .and_then(|properties| properties.paragraph.frame))
    }

    pub(super) fn drain_nested_to(&mut self, parent_level: u8) -> crate::Result<()> {
        while self
            .nested_table_builders
            .last()
            .is_some_and(|builder| builder.level > parent_level)
        {
            let mut builder = self.nested_table_builders.pop().ok_or_else(|| {
                crate::Error::ParserError("RTF nested-table builder state is missing".to_string())
            })?;
            if !builder.cell_text.is_empty()
                || !builder.cell_nested.is_empty()
                || !builder.cell_paragraphs.is_empty()
                || builder.cell_paragraph_frame.is_some()
                || !builder.cell_drawings.drawing_order.is_empty()
                || !builder.cell_story_events.is_empty()
                || builder.row.cell_count() > 0
            {
                return Err(crate::Error::MalformedDocument(
                    "RTF nested-table level ended before nestcell/nestrow".to_string(),
                ));
            }
            if builder.table.row_count() == 0 {
                return Err(crate::Error::MalformedDocument(
                    "RTF nested table has no completed rows".to_string(),
                ));
            }
            attach_pictures(
                &mut builder.cell_drawings.pictures,
                builder.table.rows_mut().last_mut(),
            );
            builder.table.inner_rows = std::mem::take(&mut builder.inner_rows).into();
            builder
                .table
                .validate_merges()
                .map_err(crate::Error::MalformedDocument)?;
            ceiling::LOGICAL_TABLE_COUNT.check(self.logical_table_count.saturating_add(1))?;
            self.logical_table_count += 1;
            let entry = crate::CellNestedTable {
                text_offset: if parent_level == 1 {
                    self.current_cell_text.len()
                } else {
                    self.nested_table_builders
                        .last()
                        .map_or(0, |parent| parent.cell_text.len())
                },
                table: builder.table,
            };
            if parent_level == 1 {
                self.current_cell_story_events
                    .push(crate::CellStoryEvent::NestedTable(
                        self.current_cell_nested.len(),
                    ));
                self.current_cell_nested.push(entry);
            } else {
                let parent = self.nested_table_builders.last_mut().ok_or_else(|| {
                    crate::Error::MalformedDocument(
                        "RTF nested table lacks a parent table".to_string(),
                    )
                })?;
                if parent.level != parent_level {
                    return Err(crate::Error::MalformedDocument(
                        "RTF nested-table parent level mismatch".to_string(),
                    ));
                }
                parent
                    .cell_story_events
                    .push(crate::CellStoryEvent::NestedTable(parent.cell_nested.len()));
                parent.cell_nested.push(entry);
            }
        }
        Ok(())
    }

    pub(super) fn finalize_nested_cell(&mut self, level: u8) -> crate::Result<()> {
        self.drain_nested_to(level)?;
        self.close_revision_at_cell_boundary(level)?;
        let previous_bytes = self.table_bytes;
        let paragraphs = self.finish_nested_cell_paragraphs(level)?;
        // A nested table has a separate text cursor at each level. The
        // parent's range must not absorb the text of any of its children.
        let range = self
            .ensure_nested_builder(level)?
            .text_tokens
            .take()
            .and_then(|r| self.token_bytes(&r));
        let terminator = self
            .pos
            .checked_sub(1)
            .and_then(|i| self.token_spans?.get(i))
            .map(|span| span.start);
        let end = self.search_start();
        let arena = self.arena;
        let builder = self.ensure_nested_builder(level)?;
        let first = std::mem::replace(&mut builder.search_start, end);
        ceiling::TABLE_ROW_CELL_COUNT.check(builder.row.cell_count().saturating_add(1))?;
        let text = std::str::from_utf8(&builder.cell_text).map_err(|_err| {
            crate::Error::MalformedDocument("invalid UTF-8 in nested table cell".to_string())
        })?;
        let mut cell = crate::Cell::new(Cow::Borrowed(arena.alloc_str(text)));
        builder.sources.push(crate::model::provenance::StorySource {
            text: range,
            terminator,
        });
        cell.set_paragraphs(paragraphs)?;
        cell.nested_tables_mut().append(&mut builder.cell_nested);
        let drawings = std::mem::take(&mut builder.cell_drawings);
        cell.picture_refs = drawings.pictures.into_boxed_slice();
        let events = std::mem::take(&mut builder.cell_story_events);
        cell.set_story_content(
            drawings.shapes,
            drawings.shape_groups,
            drawings.drawing_order,
            events,
        )?;
        let bytes = crate::table::charge_table_bytes(previous_bytes, cell.retained_bytes())?;
        builder.row.add_cell(cell);
        builder.cell_text.clear();
        if let (Some(search), Some(mark)) = (&mut self.text_provenance.search, terminator) {
            search.nested.push((mark, first..end));
        }
        self.table_bytes = bytes;
        Ok(())
    }

    pub(super) fn finalize_nested_row(&mut self, level: u8) -> crate::Result<()> {
        self.drain_nested_to(level)?;
        let state = self.current_state()?.clone();
        let mut repaired = false;
        let geometry = resolve_row_geometry(&state, &mut repaired)?;
        let cell_defaults = crate::TableRowCellDefaults {
            borders: state.table_default_borders.clone(),
            padding: state.table_default_padding.clone(),
            spacing: state.table_default_spacing.clone(),
            preferred_cell_width: resolve_preferred_width(
                state.table_default_width_unit,
                state.table_default_width_value,
                &mut repaired,
            )?,
        };
        if repaired {
            self.record_table_width_repair(self.token_offset(self.pos.saturating_sub(1)));
        }
        let previous_bytes = self.table_bytes;
        let row_mark = self.pos.saturating_sub(1);
        let builder = self.ensure_nested_builder(level)?;
        if !builder.cell_text.is_empty()
            || !builder.cell_nested.is_empty()
            || !builder.cell_paragraphs.is_empty()
            || builder.cell_paragraph_frame.is_some()
            || !builder.cell_drawings.drawing_order.is_empty()
            || !builder.cell_story_events.is_empty()
        {
            return Err(crate::Error::MalformedDocument(
                "RTF nestrow encountered an unterminated nested cell".to_string(),
            ));
        }
        if builder.row.cell_count() == 0 {
            return Err(crate::Error::MalformedDocument(
                "RTF nestrow has no nestcell".to_string(),
            ));
        }
        if !state.cell_boundaries.is_empty()
            && state.cell_boundaries.len() != builder.row.cell_count()
        {
            return Err(crate::Error::MalformedDocument(
                "RTF nested row cell boundaries do not match nestcell count".to_string(),
            ));
        }
        attach_pictures(&mut builder.cell_drawings.pictures, Some(&mut builder.row));
        let start = builder.definition.take().unwrap_or(row_mark);
        for (index, cell) in builder.row.cells_mut().iter_mut().enumerate() {
            if let Some((padding, spacing)) = state.cell_distances.get(index) {
                cell.set_padding(padding.clone());
                cell.set_spacing(spacing.clone());
            }
            if let Some(layout) = state.cell_layouts.get(index) {
                cell.set_layout(*layout);
            }
            if let Some(merge) = state.cell_merges.get(index) {
                cell.set_merge(*merge);
            }
            if let Some(revision) = state.cell_revisions.get(index) {
                cell.set_revision(*revision);
            }
            cell.set_right_boundary(state.cell_boundaries.get(index).copied());
            cell.set_preferred_width(state.cell_widths.get(index).copied().flatten());
            if let Some((borders, shading)) = state.cell_decorations.get(index) {
                cell.set_borders(borders.clone());
                cell.set_shading(*shading);
            }
        }
        builder.row.set_table_style(state.table_style);
        builder.row.set_table_rsid(state.table_rsid);
        builder.row.set_direction(state.table_row_direction);
        builder.row.set_layout(state.table_row_layout);
        builder.row.set_padding(state.table_row_padding.clone());
        builder.row.set_spacing(state.table_row_spacing.clone());
        builder.row.set_cell_defaults(cell_defaults);
        builder
            .row
            .set_positioning(state.table_row_positioning.clone());
        builder.row.set_borders(state.table_row_borders.clone());
        builder.row.set_shading(state.table_row_shading);
        builder.row.set_geometry(geometry);
        builder
            .row
            .set_autoformat_flags(state.table_autoformat_flags);
        builder.row.set_banding(state.table_row_banding);
        builder.row.set_revision(state.table_row_revision);
        ceiling::LOGICAL_TABLE_ROW_COUNT.check(builder.table.row_count().saturating_add(1))?;
        if builder
            .table
            .rows()
            .first()
            .is_some_and(|first| first.positioning() != builder.row.positioning())
        {
            return Err(crate::Error::MalformedDocument("RTF positioned-table properties must be identical for all rows in one logical table".to_string()));
        }
        builder
            .row
            .validate_paragraph_frames()
            .map_err(crate::Error::MalformedDocument)?;
        let bytes =
            crate::table::charge_table_bytes(previous_bytes, builder.row.storage_overhead())?;
        builder.inner_rows.push(crate::model::provenance::InnerRow {
            cells: std::mem::take(&mut builder.sources),
            definition: start..row_mark,
        });
        builder.table.add_row(std::mem::take(&mut builder.row));
        self.table_bytes = bytes;
        Ok(())
    }

    /// Finalize the current cell and add it to the current row.
    pub(super) fn finalize_cell(&mut self, explicit: bool) -> crate::Result<()> {
        self.drain_nested_to(1)?;
        self.close_revision_at_cell_boundary(1)?;
        if explicit
            || !self.current_cell_text.is_empty()
            || !self.current_cell_nested.is_empty()
            || !self.current_cell_paragraphs.is_empty()
            || self.current_cell_paragraph_frame.is_some()
            || !self.current_cell_drawings.drawing_order.is_empty()
            || !self.current_cell_story_events.is_empty()
        {
            ceiling::TABLE_ROW_CELL_COUNT.check(
                self.current_row
                    .as_ref()
                    .map_or(0, crate::content::table::Row::cell_count)
                    .saturating_add(1),
            )?;
            // Convert cell text to string
            let paragraphs = self.finish_table_cell_paragraphs()?;
            if let Ok(text_str) = std::str::from_utf8(&self.current_cell_text) {
                let allocated = self.arena.alloc_str(text_str);
                let index = self
                    .current_row
                    .as_ref()
                    .map_or(0, crate::content::table::Row::cell_count);
                let (padding, spacing) = self
                    .current_state()
                    .ok()
                    .and_then(|state| state.cell_distances.get(index))
                    .cloned()
                    .unwrap_or_default();
                let layout = self
                    .current_state()
                    .ok()
                    .and_then(|state| state.cell_layouts.get(index))
                    .copied()
                    .unwrap_or_default();
                let merge = self
                    .current_state()
                    .ok()
                    .and_then(|state| state.cell_merges.get(index))
                    .copied()
                    .unwrap_or_default();
                let boundary = self
                    .current_state()
                    .ok()
                    .and_then(|state| state.cell_boundaries.get(index))
                    .copied();
                let width = self
                    .current_state()
                    .ok()
                    .and_then(|state| state.cell_widths.get(index))
                    .copied()
                    .flatten();
                let (borders, shading) = self
                    .current_state()
                    .ok()
                    .and_then(|state| state.cell_decorations.get(index))
                    .cloned()
                    .unwrap_or_default();
                let mut cell = super::super::super::table::Cell::with_distances(
                    Cow::Borrowed(allocated),
                    padding,
                    spacing,
                );
                cell.set_paragraphs(paragraphs)?;
                cell.set_layout(layout);
                cell.set_merge(merge);
                cell.set_right_boundary(boundary);
                cell.set_preferred_width(width);
                cell.set_borders(borders);
                cell.set_shading(shading);
                cell.nested_tables_mut()
                    .append(&mut self.current_cell_nested);
                let drawings = std::mem::take(&mut self.current_cell_drawings);
                cell.picture_refs = drawings.pictures.into_boxed_slice();
                let events = std::mem::take(&mut self.current_cell_story_events);
                cell.set_story_content(
                    drawings.shapes,
                    drawings.shape_groups,
                    drawings.drawing_order,
                    events,
                )?;

                self.table_bytes =
                    crate::table::charge_table_bytes(self.table_bytes, cell.retained_bytes())?;
                // Add cell to current row
                if self.current_row.is_some() {
                    let table = self.tables.len();
                    let row = self
                        .current_table
                        .as_ref()
                        .map_or(0, crate::content::table::Table::row_count);
                    self.record_cell_source(table, row, index);
                    self.text_provenance.grid_mut().finish();
                    // Text between the row definition and the first cell
                    // stands in front of the table.
                    if (row, index) == (0, 0) {
                        let paragraphs = self.preceding_body_paragraphs();
                        if let Some(start) = self.text_provenance.table_starts.get_mut(table)
                            && let Some(body) = &mut start.body
                        {
                            *body = paragraphs;
                            start.offset =
                                Some(self.body_text_len.max(self.body_after_last_paragraph_break));
                        }
                    }
                }
                if let Some(row) = &mut self.current_row {
                    row.add_cell(cell);
                }
            }
        }
        if !self.current_cell_drawings.pictures.is_empty() {
            self.finish_cell_pictures();
        }
        self.current_cell_text_tokens = None;
        self.current_cell_text.clear();
        self.current_cell_paragraph_start = 0;
        self.current_cell_paragraph_frame = None;
        self.current_cell_paragraphs.clear();
        self.current_cell_drawings = DrawingStoryCapture::default();
        self.current_cell_story_events.clear();
        Ok(())
    }

    #[cold]
    pub(super) fn finish_cell_pictures(&mut self) {
        let pending = &mut self.current_cell_drawings.pictures;
        let row = self
            .current_row
            .as_mut()
            .filter(|row| row.cell_count() != 0)
            .or_else(|| self.current_table.as_mut()?.rows_mut().last_mut());
        attach_pictures(pending, row);
        // An isolated table flag can have no table at all. Keep the image
        // available to exporters without inventing a body position.
        self.text_provenance
            .unplaced_pictures
            .extend(pending.drain(..).map(|p| p.index));
    }

    /// Finalize the current row and add it to the current table.
    pub(super) fn finalize_row(&mut self) -> crate::Result<()> {
        // Finalize any pending cell
        self.finalize_cell(false)?;

        // Add row to table
        if let (Some(table), Some(row)) = (&mut self.current_table, self.current_row.take())
            && row.cell_count() > 0
        {
            row.validate_paragraph_frames()
                .map_err(crate::Error::MalformedDocument)?;
            ceiling::LOGICAL_TABLE_ROW_COUNT.check(table.row_count().saturating_add(1))?;
            if table
                .rows()
                .first()
                .is_some_and(|first| first.positioning() != row.positioning())
            {
                return Err(crate::Error::MalformedDocument("RTF positioned-table properties must be identical for all rows in one logical table".to_string()));
            }
            self.table_bytes =
                crate::table::charge_table_bytes(self.table_bytes, row.storage_overhead())?;
            table.add_row(row);
            // Notes and picture wrappers in cells also produce story events.
            // Only objects after the row can own a following deleted mark.
            if self
                .current_state()
                .is_ok_and(|s| s.destination == Destination::DocumentBody)
            {
                self.paragraph_events = self.body_story_events.len();
            }
        }

        // Start a new row for next cells
        self.current_row = Some(super::super::super::table::Row::new());
        Ok(())
    }

    /// Finalize the current table and add it to the tables list.
    pub(super) fn finalize_table(&mut self) -> crate::Result<()> {
        self.drain_nested_to(1)?;
        // Finalize any pending row
        if self.current_row.is_some() {
            self.finalize_row()?;
        } else if !self.current_cell_drawings.pictures.is_empty() {
            self.finish_cell_pictures();
        }

        // Add table to tables list
        if let Some(table) = self.current_table.take()
            && table.row_count() > 0
        {
            table
                .validate_merges()
                .map_err(crate::Error::MalformedDocument)?;
            ceiling::LOGICAL_TABLE_COUNT.check(self.logical_table_count.saturating_add(1))?;
            self.logical_table_count += 1;
            self.tables.push(table);
        }
        Ok(())
    }

    pub(super) fn finalize_table_before_non_table_body_content(
        &mut self,
        meaningful: bool,
    ) -> crate::Result<bool> {
        if meaningful
            && self
                .current_table
                .as_ref()
                .is_some_and(|table| table.row_count() > 0)
            && self.current_state().is_ok_and(|state| {
                state.destination == Destination::DocumentBody && !state.in_table
            })
        {
            self.finalize_table()?;
            return Ok(true);
        }
        Ok(false)
    }
}

// A picture between the final cell terminator and the row terminator
// belongs at the end of that cell. It cannot constitute another cell.
fn attach_pictures(pending: &mut Vec<crate::CellStoryReference>, row: Option<&mut crate::Row<'_>>) {
    if !pending.is_empty()
        && let Some(cell) = row.and_then(|row| row.cells_mut().last_mut())
    {
        let position = cell.text().len();
        for picture in pending.iter_mut() {
            picture.position = position;
        }
        let mut pictures = std::mem::take(&mut cell.picture_refs).into_vec();
        pictures.append(pending);
        cell.picture_refs = pictures.into_boxed_slice();
    }
}

// No further spans are appended after the cell closes. Geometric growth
// would leave unused slots in every single-paragraph cell in the table.
fn reserve_final_paragraph(
    paragraphs: &mut Vec<crate::CellParagraph>,
    resource: &'static str,
) -> crate::Result<()> {
    paragraphs
        .try_reserve_exact(1)
        .map_err(|_| crate::Error::AllocationFailed {
            resource,
            requested: paragraphs
                .len()
                .saturating_add(1)
                .saturating_mul(size_of::<crate::CellParagraph>()),
        })
}

impl Parser<'_> {
    /// Text at the start of a paragraph can precede the row definition.
    /// Use the cell decoder for that run. Its source must end before the
    /// row controls, outside any enclosing formatting or bookmark end.
    pub(super) fn first_cell_prefix(&self) -> Option<usize> {
        use super::{ControlWord as C, Token};
        let state = self.current_state().ok()?;
        if state.destination != Destination::DocumentBody
            || state.in_table
            || state.table_nesting_level >= 2
            || state.revision_type.is_some()
        {
            return None;
        }
        let mut depth = 0usize;
        let mut end = self.pos;
        while let Some(token) = self.tokens.get(end) {
            match token {
                Token::Text(_) | Token::Control(C::Tab | C::Unicode(_) | C::Line) => {},
                Token::OpenBrace
                    if matches!(
                        self.tokens.get(end + 1),
                        Some(Token::Control(C::Bold(_) | C::Italic(_)))
                    ) =>
                {
                    depth += 1
                },
                Token::Control(C::Bold(_) | C::Italic(_)) if depth > 0 => {},
                Token::CloseBrace if depth > 0 => depth -= 1,
                _ => break,
            }
            end += 1;
        }
        if depth != 0 {
            return None;
        }
        let mut rest = self.tokens.get(end..)?;
        while let [Token::CloseBrace, tail @ ..] = rest {
            rest = tail;
        }
        if let [
            Token::OpenBrace,
            Token::Control(C::IgnorableDestination),
            Token::Control(C::BookmarkEnd),
            Token::Text(_),
            Token::CloseBrace,
            tail @ ..,
        ] = rest
        {
            rest = tail;
        }
        matches!(rest.first(), Some(Token::Control(C::TableRowDefaults))).then_some(end)
    }
}
