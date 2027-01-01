mod inline;
mod table;

use super::ceiling;
use super::{
    ControlWord, Cow, Formatting, ParsedBodyStoryEvent, Parser, RtfEncoding, SmallVec, State,
    Token, control_symbol_text, is_section_control, require_parameterless,
};
use crate::review::{DeletedRun, DeletionStory};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct StoryBaseline {
    ordinary: crate::CharacterBaseline,
    associated: Option<crate::AssociatedCharacterBaseline>,
}

fn effective_story_baseline(formatting: Formatting) -> StoryBaseline {
    let ordinary = match formatting.character_positioning.baseline {
        crate::CharacterBaseline::Normal if formatting.superscript => {
            crate::CharacterBaseline::Superscript
        },
        crate::CharacterBaseline::Normal if formatting.subscript => {
            crate::CharacterBaseline::Subscript
        },
        baseline => baseline,
    };
    StoryBaseline {
        ordinary,
        associated: formatting.associated.baseline,
    }
}

/// A story paragraph or note stores one character format. Keep the first
/// visible run and record when its formatting cannot describe later text.
fn observe_story_formatting(
    first: &mut Option<Formatting>,
    formatting: Formatting,
    mixed_baselines: &std::cell::RefCell<Vec<usize>>,
    offset: usize,
) -> bool {
    let initial = first.get_or_insert(formatting);
    if *initial == formatting {
        return false;
    }
    if effective_story_baseline(*initial) != effective_story_baseline(formatting) {
        mixed_baselines.borrow_mut().push(offset);
    }
    true
}

fn story_formatting(fallback: Formatting, first: Option<Formatting>) -> Formatting {
    let mut formatting = first.unwrap_or(fallback);
    let baseline = effective_story_baseline(formatting);
    formatting.character_positioning.baseline = baseline.ordinary;
    formatting.superscript = matches!(baseline.ordinary, crate::CharacterBaseline::Superscript);
    formatting.subscript = matches!(baseline.ordinary, crate::CharacterBaseline::Subscript);
    formatting
}

impl<'a> Parser<'a> {
    /// Parse header or footer content.
    pub(super) fn parse_header_footer_content(&mut self) -> crate::Result<()> {
        let first = self.search_start();
        let hf_type = self.current_hf_type.ok_or_else(|| {
            crate::Error::MalformedDocument("Header/footer type not set".to_string())
        })?;

        let mut hf = super::super::super::section::HeaderFooter::new(hf_type);
        self.current_hf_shapes.clear();
        self.current_hf_shape_groups.clear();
        self.current_hf_drawing_order.clear();
        self.current_hf_story_events.clear();
        self.current_hf_story_offset = 0;
        let mut text_buffer = SmallVec::<[u8; 256]>::new();
        let mut first_formatting = None;
        let mut deletions = Vec::new();
        let mut pending_paragraph_break = false;
        let earlier_pictures = self.text_provenance.story_pictures;
        let earlier_rows = self.text_provenance.story_rows;
        let mut cells = table::Cells::default();
        let default_state = State::default();
        let mut inert_section_format = false;

        while self.pos < self.tokens.len() {
            if self.deleted_story_text(&mut deletions, pending_paragraph_break)? {
                continue;
            }
            if self.story_cell_text(
                &mut first_formatting,
                table::Destination::Header(
                    &mut cells,
                    &mut text_buffer,
                    &mut pending_paragraph_break,
                ),
            )? {
                continue;
            }
            let Some(token) = self.tokens.get(self.pos) else {
                break;
            };
            let origin = self.pos;
            match token {
                Token::CloseBrace => {
                    // A field or drawing can occupy the entire paragraph
                    // without contributing any transport text.
                    if !text_buffer.is_empty()
                        || (!pending_paragraph_break
                            && (!self.current_hf_story_events.is_empty()
                                || self.text_provenance.story_pictures > earlier_pictures))
                    {
                        if let Ok(text) = std::str::from_utf8(&text_buffer) {
                            self.close_header_footer_paragraph_source(Some(origin));
                            let state = self.current_state().ok().unwrap_or(&default_state);
                            let text_alloc = self.arena.alloc_str(text);
                            let para = super::super::super::section::HeaderFooterParagraph::new(
                                Cow::Borrowed(text_alloc),
                                story_formatting(state.formatting, first_formatting),
                                state.paragraph,
                            );
                            hf.add_paragraph(para);
                        }
                        text_buffer.clear();
                    }
                    self.pos += 1;
                    break;
                },
                Token::OpenBrace => {
                    inert_section_format = false;
                    self.parse_header_footer_group(
                        &mut hf,
                        &mut cells,
                        &mut text_buffer,
                        &mut pending_paragraph_break,
                        &mut first_formatting,
                        &mut deletions,
                    )?;
                },
                Token::Control(control @ (ControlWord::Par | ControlWord::Line)) => {
                    let paragraph_break = matches!(control, ControlWord::Par);
                    self.text_provenance.flattened_story_paragraphs |= !paragraph_break;

                    inert_section_format = false;
                    self.pos += 1;
                    if pending_paragraph_break {
                        self.current_hf_story_offset =
                            self.current_hf_story_offset.saturating_add(1);
                    }
                    let text = std::str::from_utf8(&text_buffer).map_err(|error| {
                        crate::Error::InvalidUnicode(format!(
                            "invalid UTF-8 in header/footer story: {error}"
                        ))
                    })?;
                    self.story_run(origin, 1, true);
                    self.close_header_footer_paragraph_source(Some(origin));
                    let state = self.current_state().ok().unwrap_or(&default_state);
                    let text_alloc = self.arena.alloc_str(text);
                    hf.add_paragraph(super::super::super::section::HeaderFooterParagraph::new(
                        Cow::Borrowed(text_alloc),
                        story_formatting(state.formatting, first_formatting),
                        state.paragraph,
                    ));
                    text_buffer.clear();
                    if paragraph_break {
                        first_formatting = None;
                    }
                    pending_paragraph_break = true;
                },
                Token::Control(ControlWord::Page(param)) => {
                    require_parameterless(*param, "page")?;
                    self.pos += 1;
                    if pending_paragraph_break {
                        self.current_hf_story_offset =
                            self.current_hf_story_offset.saturating_add(1);
                        pending_paragraph_break = false;
                    }
                    self.current_hf_story_events
                        .push(crate::StoryEvent::PageBreak(crate::PageBreak::new(
                            self.current_hf_story_offset,
                        )));
                },
                Token::Control(ControlWord::Tab) => {
                    inert_section_format = false;
                    self.pos += 1;
                    if pending_paragraph_break {
                        self.current_hf_story_offset =
                            self.current_hf_story_offset.saturating_add(1);
                        pending_paragraph_break = false;
                    }
                    self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                        &mut first_formatting,
                        self.current_state()
                            .ok()
                            .unwrap_or(&default_state)
                            .formatting,
                        &self.mixed_story_baselines,
                        self.token_offset(self.pos),
                    );
                    text_buffer.push(b'\t');
                    self.current_hf_story_offset = self.current_hf_story_offset.saturating_add(1);
                    self.observe_header_footer_text(origin, 1, "\t");
                },
                Token::Text(_) | Token::Control(ControlWord::Unicode(_)) => {
                    let decoded = self.parse_story_text_run()?;
                    if !decoded.is_empty() {
                        inert_section_format = false;
                        if pending_paragraph_break {
                            self.current_hf_story_offset =
                                self.current_hf_story_offset.saturating_add(1);
                            pending_paragraph_break = false;
                        }
                        self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                            &mut first_formatting,
                            self.current_state()
                                .ok()
                                .unwrap_or(&default_state)
                                .formatting,
                            &self.mixed_story_baselines,
                            self.token_offset(self.pos),
                        );
                    }
                    text_buffer.extend_from_slice(decoded.as_bytes());
                    self.current_hf_story_offset =
                        self.current_hf_story_offset.saturating_add(decoded.len());
                    if !decoded.is_empty() {
                        self.observe_header_footer_text(
                            origin,
                            inline::character_count(&decoded),
                            &decoded,
                        );
                    }
                },
                Token::Control(control) if control_symbol_text(control).is_some() => {
                    inert_section_format = false;
                    self.pos += 1;
                    if pending_paragraph_break {
                        self.current_hf_story_offset =
                            self.current_hf_story_offset.saturating_add(1);
                        pending_paragraph_break = false;
                    }
                    let value = control_symbol_text(control).unwrap_or_default();
                    if !value.is_empty() {
                        self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                            &mut first_formatting,
                            self.current_state()
                                .ok()
                                .unwrap_or(&default_state)
                                .formatting,
                            &self.mixed_story_baselines,
                            self.token_offset(self.pos),
                        );
                    }
                    text_buffer.extend_from_slice(value.as_bytes());
                    self.current_hf_story_offset = self
                        .current_hf_story_offset
                        .saturating_add(control_symbol_text(control).unwrap_or_default().len());
                    self.observe_header_footer_text(origin, inline::character_count(value), value);
                },
                Token::Control(ControlWord::SectionDefault) => {
                    self.pos += 1;
                    inert_section_format = true;
                },
                Token::Control(ControlWord::SectionBreak) if inert_section_format => {
                    self.pos += 1;
                    inert_section_format = false;
                },
                Token::Control(control) if inert_section_format && is_section_control(control) => {
                    self.pos += 1;
                },
                Token::Control(ControlWord::Unknown(_, _)) => {
                    let token = self.pos;
                    self.pos += 1;
                    self.preserve_unknown_control(token)?;
                },
                Token::Control(control) => {
                    self.pos += 1;
                    self.apply_control_word(control)?;
                },
                Token::Binary(_) => {
                    self.pos += 1;
                },
            }
        }

        while hf.text().len() < self.current_hf_story_offset {
            hf.add_paragraph(super::super::super::section::HeaderFooterParagraph::new(
                Cow::Borrowed(""),
                default_state.formatting,
                default_state.paragraph,
            ));
        }
        hf.shapes = std::mem::take(&mut self.current_hf_shapes);
        hf.shape_groups = std::mem::take(&mut self.current_hf_shape_groups);
        hf.drawing_order = std::mem::take(&mut self.current_hf_drawing_order);
        hf.story_events = std::mem::take(&mut self.current_hf_story_events);
        crate::field::validate_story_events(
            &hf.text(),
            &hf.shapes,
            &hf.shape_groups,
            &hf.drawing_order,
            &hf.story_events,
            "header/footer",
        )?;

        // Headers and footers attach to the section currently being defined.
        if !self.section_properties_active {
            self.begin_section()?;
        }
        let section_index = self.sections.len().saturating_sub(1);
        let story_index = self
            .sections
            .last()
            .map_or(0, |section| section.headers_footers.len());
        self.store_deletions(
            DeletionStory::HeaderFooter(section_index, story_index),
            deletions,
        );
        if self.text_provenance.story_rows > earlier_rows {
            cells.record(&mut self.text_provenance, section_index, story_index, &hf)?;
            self.text_provenance
                .story_tables
                .push((section_index, story_index));
        }
        self.record_header_footer_sources(section_index, story_index, hf.paragraphs.len());
        self.search_owner(
            first,
            crate::edit::TextLocation::Story(crate::edit::StoryId::HeaderFooter(
                section_index,
                story_index,
            )),
        );
        self.sections
            .last_mut()
            .ok_or_else(|| crate::Error::MalformedDocument("no active RTF section".to_string()))?
            .add_header_footer(hf);

        self.current_hf_type = None;
        Ok(())
    }

    fn parse_header_footer_group(
        &mut self,
        hf: &mut super::super::super::section::HeaderFooter<'a>,
        cells: &mut table::Cells,
        text_buffer: &mut SmallVec<[u8; 256]>,
        pending_paragraph_break: &mut bool,
        first_formatting: &mut Option<Formatting>,
        deletions: &mut Vec<DeletedRun>,
    ) -> crate::Result<()> {
        self.reject_non_body_custom_xml_markup_group()?;
        if self.is_story_math() {
            return self.parse_story_math(
                self.current_hf_story_offset + usize::from(*pending_paragraph_break),
                if self.current_state()?.destination == super::Destination::Header {
                    "header"
                } else {
                    "footer"
                },
            );
        }
        let picture = self.story_picture(
            crate::picture::Owner::Text(self.header_slot()),
            self.current_hf_story_offset + usize::from(*pending_paragraph_break),
            self.current_hf_story_events.len(),
        )?;
        if picture || self.is_root_drawing_group() {
            if *pending_paragraph_break {
                self.current_hf_story_offset = self.current_hf_story_offset.saturating_add(1);
                *pending_paragraph_break = false;
            }
            return if picture { Ok(()) } else { self.parse_group() };
        }
        if matches!(
            self.tokens.get(self.pos + 1),
            Some(Token::Control(ControlWord::Field))
        ) {
            if *pending_paragraph_break {
                self.current_hf_story_offset = self.current_hf_story_offset.saturating_add(1);
                *pending_paragraph_break = false;
            }
            self.pos += 1;
            self.story_field(deletions)?;
            return self.skip_until_close_brace();
        }
        if matches!(
            self.tokens.get(self.pos..self.pos + 3),
            Some([
                Token::OpenBrace,
                Token::Control(ControlWord::IgnorableDestination),
                Token::Control(ControlWord::LegacyDrawingObject),
            ])
        ) {
            return self.parse_group();
        }
        if matches!(
            self.tokens.get(self.pos + 1),
            Some(Token::Control(ControlWord::IgnorableDestination))
        ) {
            self.pos += 1;
            return self.preserve_unknown_destination();
        }
        let state = self.current_state()?.clone();
        self.states.push(state);
        self.pos += 1;
        loop {
            if self.deleted_story_text(deletions, *pending_paragraph_break)? {
                continue;
            }
            if self.story_cell_text(
                first_formatting,
                table::Destination::Header(cells, text_buffer, pending_paragraph_break),
            )? {
                continue;
            }
            let origin = self.pos;
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    self.states.pop();
                    return Ok(());
                },
                Some(Token::OpenBrace) => {
                    self.parse_header_footer_group(
                        hf,
                        cells,
                        text_buffer,
                        pending_paragraph_break,
                        first_formatting,
                        deletions,
                    )?;
                },
                Some(Token::Control(ControlWord::Tab)) => {
                    self.pos += 1;
                    if *pending_paragraph_break {
                        self.current_hf_story_offset =
                            self.current_hf_story_offset.saturating_add(1);
                        *pending_paragraph_break = false;
                    }
                    self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                        first_formatting,
                        self.current_state()?.formatting,
                        &self.mixed_story_baselines,
                        self.token_offset(self.pos),
                    );
                    text_buffer.push(b'\t');
                    self.current_hf_story_offset += 1;
                    self.observe_header_footer_text(origin, 1, "\t");
                },
                Some(Token::Control(control @ (ControlWord::Par | ControlWord::Line))) => {
                    let paragraph_break = matches!(control, ControlWord::Par);
                    self.text_provenance.flattened_story_paragraphs |= !paragraph_break;

                    self.pos += 1;
                    if *pending_paragraph_break {
                        self.current_hf_story_offset =
                            self.current_hf_story_offset.saturating_add(1);
                    }
                    let text = std::str::from_utf8(text_buffer).map_err(|error| {
                        crate::Error::InvalidUnicode(format!(
                            "invalid UTF-8 in header/footer story: {error}"
                        ))
                    })?;
                    self.story_run(origin, 1, true);
                    self.close_header_footer_paragraph_source(Some(origin));
                    let state = self.current_state()?.clone();
                    let text_alloc = self.arena.alloc_str(text);
                    hf.add_paragraph(super::super::super::section::HeaderFooterParagraph::new(
                        Cow::Borrowed(text_alloc),
                        story_formatting(state.formatting, *first_formatting),
                        state.paragraph,
                    ));
                    text_buffer.clear();
                    if paragraph_break {
                        *first_formatting = None;
                    }
                    *pending_paragraph_break = true;
                },
                Some(Token::Control(ControlWord::Page(param))) => {
                    require_parameterless(*param, "page")?;
                    self.pos += 1;
                    if *pending_paragraph_break {
                        self.current_hf_story_offset =
                            self.current_hf_story_offset.saturating_add(1);
                        *pending_paragraph_break = false;
                    }
                    self.current_hf_story_events
                        .push(crate::StoryEvent::PageBreak(crate::PageBreak::new(
                            self.current_hf_story_offset,
                        )));
                },
                Some(Token::Text(_) | Token::Control(ControlWord::Unicode(_))) => {
                    let decoded = self.parse_story_text_run()?;
                    if !decoded.is_empty() && *pending_paragraph_break {
                        self.current_hf_story_offset =
                            self.current_hf_story_offset.saturating_add(1);
                        *pending_paragraph_break = false;
                    }
                    if !decoded.is_empty() {
                        self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                            first_formatting,
                            self.current_state()?.formatting,
                            &self.mixed_story_baselines,
                            self.token_offset(self.pos),
                        );
                    }
                    text_buffer.extend_from_slice(decoded.as_bytes());
                    self.current_hf_story_offset += decoded.len();
                    if !decoded.is_empty() {
                        self.observe_header_footer_text(
                            origin,
                            inline::character_count(&decoded),
                            &decoded,
                        );
                    }
                },
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    if *pending_paragraph_break {
                        self.current_hf_story_offset =
                            self.current_hf_story_offset.saturating_add(1);
                        *pending_paragraph_break = false;
                    }
                    let value = control_symbol_text(control).unwrap_or_default();
                    if !value.is_empty() {
                        self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                            first_formatting,
                            self.current_state()?.formatting,
                            &self.mixed_story_baselines,
                            self.token_offset(self.pos),
                        );
                    }
                    text_buffer.extend_from_slice(value.as_bytes());
                    self.current_hf_story_offset += value.len();
                    self.pos += 1;
                    self.observe_header_footer_text(origin, inline::character_count(value), value);
                },
                Some(Token::Control(ControlWord::Unknown(_, _))) => {
                    let token = self.pos;
                    self.pos += 1;
                    self.preserve_unknown_control(token)?;
                },
                Some(Token::Control(control)) => {
                    let control = *control;
                    self.pos += 1;
                    self.apply_control_word(&control)?;
                },
                Some(Token::Binary(_)) => {
                    self.states.pop();
                    return Err(crate::Error::MalformedDocument(
                        "RTF header/footer story cannot contain direct binary data".to_string(),
                    ));
                },
                None => {
                    self.states.pop();
                    return Err(crate::Error::UnexpectedEof);
                },
            }
        }
    }

    pub(super) fn parse_destination_unicode_sequence(
        &mut self,
        first_code: i32,
    ) -> crate::Result<String> {
        let skip = self.current_state()?.unicode_skip;
        self.parse_destination_unicode(first_code, skip)
    }

    /// The same for a destination that follows `\uc` changes itself.
    pub(super) fn parse_destination_unicode(
        &mut self,
        first_code: i32,
        skip: i32,
    ) -> crate::Result<String> {
        let encoding = self.current_state()?.encoding;
        let (decoded, remainder) = self.parse_unicode_with_remainder(first_code, skip)?;
        self.append_unicode_tail(decoded, remainder, encoding)
    }

    /// Consume a text run in a formatted story. The bytes following the
    /// \uc fallback still belong to the same font as the Unicode character.
    pub(super) fn parse_story_text_run(&mut self) -> crate::Result<String> {
        let origin = self.pos;
        let text = self.decode_story_run()?;
        if self.text_provenance.tracking.is_some() {
            self.story_text(origin, self.pos, &text);
        }
        Ok(text)
    }

    fn decode_story_run(&mut self) -> crate::Result<String> {
        let first_code = match self.tokens.get(self.pos) {
            Some(Token::Control(ControlWord::Unicode(code))) => *code,
            Some(Token::Text(text)) => {
                self.pos += 1;
                return self.decode_transport_text_for_current_font(text);
            },
            _ => return Err(super::parser_classification_error()),
        };
        let state = self.current_state()?;
        let encoding = self.effective_text_encoding(state)?;
        let skip = state.unicode_skip.max(0) as usize;
        let mut utf16 = super::unicode::UnicodeRun::default();
        if skip == 0 {
            // A story consumes text in bounded chunks. With no fallback
            // characters to skip, the next chunk can start at any scalar.
            // Keep the wire sequence intact for the editable run view.
            let limit = crate::parser::STORY_UNITS;
            while let Some(Token::Control(ControlWord::Unicode(code))) = self.tokens.get(self.pos) {
                let unit = *code as u16;
                let left = limit - utf16.len();
                if left == 0 || (left == 1 && (0xd800..=0xdbff).contains(&unit)) {
                    break;
                }
                utf16.push(unit, self.pos);
                self.pos += 1;
            }
            return self.decode_bounded_utf16(&utf16, "RTF destination Unicode");
        }
        let awaiting = self.collect_unicode_run(first_code, skip, &mut utf16, true)?;
        let remainder = self
            .story_fallback(skip.saturating_mul(awaiting), true)?
            .unwrap_or_default();
        let decoded = self.decode_bounded_utf16(&utf16, "RTF destination Unicode")?;
        self.append_unicode_tail(decoded, remainder, encoding)
    }

    fn append_unicode_tail(
        &self,
        mut decoded: String,
        remainder: String,
        encoding: RtfEncoding,
    ) -> crate::Result<String> {
        let fallback = self.decode_transport_text_strict_with_encoding(&remainder, encoding)?;
        let observed = decoded
            .len()
            .checked_add(fallback.len())
            .ok_or_else(|| ceiling::UNICODE_FALLBACK_TEXT.exceeded(usize::MAX))?;
        ceiling::UNICODE_FALLBACK_TEXT.check(observed)?;
        decoded
            .try_reserve_exact(fallback.len())
            .map_err(|_error| crate::Error::AllocationFailed {
                resource: "RTF Unicode fallback text",
                requested: observed,
            })?;
        decoded.push_str(&fallback);
        Ok(decoded)
    }

    fn note_format(
        &mut self,
        first: &mut Option<Formatting>,
        fonts: &mut Vec<(u32, u16)>,
    ) -> crate::Result<()> {
        let mut format = self.current_state()?.formatting;
        if let Some(initial) = first {
            let previous = fonts.last().map_or(initial.font_ref, |v| v.1);
            if previous != format.font_ref {
                // The note body byte limit is well below the u32 range.
                fonts.push((self.current_note_buffer.len() as u32, format.font_ref));
            }
            // Font changes are retained separately. Compare the remaining
            // properties with the first run as for other mixed stories.
            format.font_ref = initial.font_ref;
        }
        self.text_provenance.mixed_story_formatting |= observe_story_formatting(
            first,
            format,
            &self.mixed_story_baselines,
            self.token_offset(self.pos),
        );
        Ok(())
    }

    /// Parse footnote or endnote content.
    pub(super) fn parse_note(&mut self, is_footnote: bool) -> crate::Result<()> {
        self.text_provenance.cell_marks |= self.current_state().is_ok_and(|s| s.in_table);
        let first = self.search_start();
        let mut is_footnote = is_footnote;
        // The note group's own state carries the enclosing table flag; the
        // state below it is the destination the reference stands in.
        let in_body_text = self.current_state().is_ok_and(|state| !state.in_table)
            && self
                .states
                .len()
                .checked_sub(2)
                .and_then(|index| self.states.get(index))
                .is_some_and(|state| state.destination == super::Destination::DocumentBody);
        ceiling::NOTE_COUNT.check(self.notes.len() + 1)?;
        self.current_note_buffer.clear();
        self.current_note_shapes.clear();
        self.current_note_shape_groups.clear();
        self.current_note_drawing_order.clear();
        self.current_note_story_events.clear();
        let mut first_formatting = None;
        let mut deletions = Vec::new();
        let mut fonts = Vec::new();
        let mut line_breaks = Vec::new();
        let mut reference = String::from(if is_footnote { "1" } else { "i" });
        let mut explicit_reference = false;
        self.current_note_text_tokens = None;
        let mut close_token = None;

        while self.pos < self.tokens.len() {
            if self.deleted_story_text(&mut deletions, false)? {
                continue;
            }
            if self.story_cell_text(&mut first_formatting, table::Destination::Note(&mut fonts))? {
                continue;
            }
            let Some(token) = self.tokens.get(self.pos) else {
                break;
            };
            let origin = self.pos;
            let before = self.current_note_buffer.len();
            match token {
                Token::CloseBrace => {
                    close_token = Some(self.pos);
                    self.pos += 1;
                    break;
                },
                Token::OpenBrace => {
                    self.parse_note_group(
                        &mut first_formatting,
                        &mut deletions,
                        &mut line_breaks,
                        &mut fonts,
                    )?;
                },
                Token::Control(ControlWord::FootnoteNumber(n)) => {
                    self.pos += 1;
                    reference = n.to_string();
                    explicit_reference = true;
                },
                Token::Control(ControlWord::Tab) => {
                    self.pos += 1;
                    self.note_format(&mut first_formatting, &mut fonts)?;
                    self.current_note_buffer.push(b'\t');
                },
                Token::Control(control @ (ControlWord::Par | ControlWord::Line)) => {
                    if matches!(control, ControlWord::Line) {
                        line_breaks.push(self.current_note_buffer.len());
                    }
                    self.pos += 1;
                    self.current_note_buffer.push(b'\n');
                },
                Token::Control(ControlWord::Page(param)) => {
                    require_parameterless(*param, "page")?;
                    self.pos += 1;
                    self.current_note_story_events
                        .push(crate::StoryEvent::PageBreak(crate::PageBreak::new(
                            self.current_note_buffer.len(),
                        )));
                },
                Token::Text(_) | Token::Control(ControlWord::Unicode(_)) => {
                    let decoded = self.parse_story_text_run()?;
                    if !decoded.is_empty() {
                        self.note_format(&mut first_formatting, &mut fonts)?;
                    }
                    self.current_note_buffer
                        .extend_from_slice(decoded.as_bytes());
                },
                Token::Control(control) if control_symbol_text(control).is_some() => {
                    self.pos += 1;
                    let value = control_symbol_text(control).unwrap_or_default();
                    if !value.is_empty() {
                        self.note_format(&mut first_formatting, &mut fonts)?;
                    }
                    self.current_note_buffer.extend_from_slice(value.as_bytes());
                },
                // `\ftnalt` turns a `\footnote` destination into an endnote.
                Token::Control(ControlWord::Unknown("ftnalt", None)) => {
                    self.pos += 1;
                    is_footnote = false;
                },
                Token::Control(ControlWord::Unknown(_, _)) => {
                    let token = self.pos;
                    self.pos += 1;
                    self.preserve_unknown_control(token)?;
                },
                Token::Control(control) => {
                    self.pos += 1;
                    self.apply_control_word(control)?;
                },
                Token::Binary(_) => {
                    self.pos += 1;
                },
            }
            if self.current_note_buffer.len() != before {
                self.observe_note_text(origin);
                self.note_run(origin, before)?;
            }
            ceiling::NOTE_TEXT_BYTES.check(self.current_note_buffer.len())?;
        }

        if !is_footnote && !explicit_reference {
            reference = String::from("i");
        }
        // A mark before a terminal table ends the preceding paragraph.
        // There is no empty text paragraph after it.
        if self
            .text_provenance
            .story_runs
            .last()
            .is_some_and(|run| run.before_table)
        {
            if let Some((i, paragraphs)) = self.text_provenance.note_paragraphs.last_mut()
                && *i == self.notes.len()
                && paragraphs.ends_with('\n')
            {
                paragraphs.pop();
            } else if self.current_note_buffer.ends_with(b"\n") {
                self.current_note_buffer.pop();
            }
        }
        let content = std::str::from_utf8(&self.current_note_buffer).map_err(|error| {
            crate::Error::InvalidUnicode(format!("invalid note Unicode: {error}"))
        })?;
        let content_alloc = self.arena.alloc_str(content);
        let mut note = if is_footnote {
            super::super::super::section::Note::footnote(
                Cow::Owned(reference),
                Cow::Borrowed(content_alloc),
            )
        } else {
            super::super::super::section::Note::endnote(
                Cow::Owned(reference),
                Cow::Borrowed(content_alloc),
            )
        };
        note.position = self.body_text_len;
        note.shapes = std::mem::take(&mut self.current_note_shapes);
        note.shape_groups = std::mem::take(&mut self.current_note_shape_groups);
        note.drawing_order = std::mem::take(&mut self.current_note_drawing_order);
        note.story_events = std::mem::take(&mut self.current_note_story_events);

        if let Ok(state) = self.current_state() {
            note.formatting = story_formatting(state.formatting, first_formatting);
        }

        let aggregate = note
            .text_bytes()
            .and_then(|added| self.note_text_bytes.checked_add(added))
            .unwrap_or(usize::MAX);
        ceiling::AGGREGATE_NOTE_TEXT_BYTES.check(aggregate)?;
        note.validate()?;
        self.note_text_bytes = aggregate;
        let index = self.notes.len();
        self.store_deletions(DeletionStory::Note(index), deletions);
        self.record_note_source(index, close_token);
        self.search_owner(
            first,
            crate::edit::TextLocation::Story(crate::edit::StoryId::Note(index)),
        );
        if !fonts.is_empty() {
            self.text_provenance.note_fonts.insert(index, fonts);
        }
        if !line_breaks.is_empty() {
            self.text_provenance.note_lines.insert(index, line_breaks);
        }
        self.notes.push(note);
        self.note_in_body_text.push(in_body_text);
        self.body_story_events
            .push(ParsedBodyStoryEvent::Resolved(crate::BodyStoryEvent::Note(
                index,
            )));

        Ok(())
    }

    pub(super) fn parse_note_group(
        &mut self,
        first_formatting: &mut Option<Formatting>,
        deletions: &mut Vec<DeletedRun>,
        line_breaks: &mut Vec<usize>,
        fonts: &mut Vec<(u32, u16)>,
    ) -> crate::Result<()> {
        self.reject_non_body_custom_xml_markup_group()?;
        if self.is_story_math() {
            return self.parse_story_math(self.current_note_buffer.len(), "note");
        }
        if self.story_picture(
            crate::picture::Owner::Text(crate::math::Story::Note(self.notes.len())),
            self.current_note_buffer.len(),
            self.current_note_story_events.len(),
        )? {
            return Ok(());
        }
        if self.is_root_drawing_group() {
            return self.parse_group();
        }
        if matches!(
            self.tokens.get(self.pos + 1),
            Some(Token::Control(ControlWord::Field))
        ) {
            self.pos += 1;
            self.story_field(deletions)?;
            return self.skip_until_close_brace();
        }
        if !matches!(self.tokens.get(self.pos), Some(Token::OpenBrace)) {
            return Err(crate::Error::MalformedDocument(
                "RTF note nested-group parser is not at an opening brace".to_string(),
            ));
        }
        if matches!(
            self.tokens.get(self.pos + 1),
            Some(Token::Control(ControlWord::IgnorableDestination))
        ) {
            self.pos += 1;
            return self.preserve_unknown_destination();
        }
        ceiling::NOTE_STORY_GROUP_NESTING.check(self.states.len().saturating_add(1))?;
        let state = self.current_state()?.clone();
        self.states.push(state);
        self.pos += 1;
        loop {
            if self.deleted_story_text(deletions, false)? {
                continue;
            }
            if self.story_cell_text(first_formatting, table::Destination::Note(fonts))? {
                continue;
            }
            let origin = self.pos;
            let before = self.current_note_buffer.len();
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    self.states.pop();
                    return Ok(());
                },
                Some(Token::OpenBrace) => {
                    self.parse_note_group(first_formatting, deletions, line_breaks, fonts)?
                },
                Some(Token::Control(ControlWord::Tab)) => {
                    self.pos += 1;
                    self.note_format(first_formatting, fonts)?;
                    self.current_note_buffer.push(b'\t');
                },
                Some(Token::Control(control @ (ControlWord::Par | ControlWord::Line))) => {
                    if matches!(control, ControlWord::Line) {
                        line_breaks.push(self.current_note_buffer.len());
                    }
                    self.pos += 1;
                    self.current_note_buffer.push(b'\n');
                },
                Some(Token::Control(ControlWord::Page(param))) => {
                    require_parameterless(*param, "page")?;
                    self.pos += 1;
                    self.current_note_story_events
                        .push(crate::StoryEvent::PageBreak(crate::PageBreak::new(
                            self.current_note_buffer.len(),
                        )));
                },
                Some(Token::Text(_) | Token::Control(ControlWord::Unicode(_))) => {
                    let decoded = self.parse_story_text_run()?;
                    if !decoded.is_empty() {
                        self.note_format(first_formatting, fonts)?;
                    }
                    self.current_note_buffer
                        .extend_from_slice(decoded.as_bytes());
                },
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    let value = control_symbol_text(control).unwrap_or_default();
                    if !value.is_empty() {
                        self.note_format(first_formatting, fonts)?;
                    }
                    self.current_note_buffer.extend_from_slice(value.as_bytes());
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::Footnote | ControlWord::Endnote)) => {
                    self.states.pop();
                    return Err(crate::Error::MalformedDocument(
                        "RTF note story cannot contain a nested note destination".to_string(),
                    ));
                },
                Some(Token::Control(ControlWord::Unknown(_, _))) => {
                    let token = self.pos;
                    self.pos += 1;
                    self.preserve_unknown_control(token)?;
                },
                Some(Token::Control(control)) => {
                    let control = *control;
                    self.pos += 1;
                    self.apply_control_word(&control)?;
                },
                Some(Token::Binary(_)) => {
                    self.states.pop();
                    return Err(crate::Error::MalformedDocument(
                        "RTF note story cannot contain direct binary data".to_string(),
                    ));
                },
                None => {
                    self.states.pop();
                    return Err(crate::Error::UnexpectedEof);
                },
            }
            self.note_run(origin, before)?;
            if self.current_note_buffer.len() > super::super::super::section::MAX_NOTE_BODY_BYTES {
                self.states.pop();
                return Err(ceiling::NOTE_TEXT_BYTES.exceeded(self.current_note_buffer.len()));
            }
        }
    }
}
