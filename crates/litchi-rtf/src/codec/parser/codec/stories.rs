use super::{
    ControlWord, Cow, Formatting, MAX_STORY_GROUP_DEPTH, MAX_TEXT_INTERMEDIATE_BYTES,
    ParsedBodyStoryEvent, Parser, RtfEncoding, SmallVec, State, Token, control_symbol_text,
    is_section_control, require_parameterless,
};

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
        let mut pending_paragraph_break = false;
        let default_state = State::default();
        let mut inert_section_format = false;

        while let Some(token) = self.tokens.get(self.pos) {
            let origin = self.pos;
            match token {
                Token::CloseBrace => {
                    if !text_buffer.is_empty() {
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
                        &mut text_buffer,
                        &mut pending_paragraph_break,
                        &mut first_formatting,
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
                    self.observe_header_footer_text(origin);
                },
                Token::Control(ControlWord::Unicode(code)) => {
                    inert_section_format = false;
                    if pending_paragraph_break {
                        self.current_hf_story_offset =
                            self.current_hf_story_offset.saturating_add(1);
                        pending_paragraph_break = false;
                    }
                    let decoded =
                        self.parse_destination_unicode_sequence_for_current_font(*code)?;
                    if !decoded.is_empty() {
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
                    self.observe_header_footer_text(origin);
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
                    self.observe_header_footer_text(origin);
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
                Token::Text(text) => {
                    let decoded = self.decode_transport_text_for_current_font(text)?;
                    self.pos += 1;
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
                        self.observe_header_footer_text(origin);
                    }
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
        self.record_header_footer_sources(section_index, story_index, hf.paragraphs.len());
        self.sections
            .last_mut()
            .ok_or_else(|| crate::Error::MalformedDocument("no active RTF section".to_string()))?
            .add_header_footer(hf);

        self.current_hf_type = None;
        Ok(())
    }

    pub(super) fn parse_header_footer_group(
        &mut self,
        hf: &mut super::super::super::section::HeaderFooter<'a>,
        text_buffer: &mut SmallVec<[u8; 256]>,
        pending_paragraph_break: &mut bool,
        first_formatting: &mut Option<Formatting>,
    ) -> crate::Result<()> {
        self.reject_non_body_custom_xml_markup_group()?;
        if self.is_root_drawing_group() {
            if *pending_paragraph_break {
                self.current_hf_story_offset = self.current_hf_story_offset.saturating_add(1);
                *pending_paragraph_break = false;
            }
            return self.parse_group();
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
            self.parse_field()?;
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
                        text_buffer,
                        pending_paragraph_break,
                        first_formatting,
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
                    self.observe_header_footer_text(origin);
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
                Some(Token::Control(ControlWord::Unicode(code))) => {
                    if *pending_paragraph_break {
                        self.current_hf_story_offset =
                            self.current_hf_story_offset.saturating_add(1);
                        *pending_paragraph_break = false;
                    }
                    let code = *code;
                    let decoded = self.parse_destination_unicode_sequence_for_current_font(code)?;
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
                    self.observe_header_footer_text(origin);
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
                    self.observe_header_footer_text(origin);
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
                Some(Token::Text(text)) => {
                    let decoded = self.decode_transport_text_for_current_font(text)?;
                    self.pos += 1;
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
                        self.observe_header_footer_text(origin);
                    }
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
        let encoding = self.current_state()?.encoding;
        self.parse_destination_unicode_sequence_with_encoding(first_code, encoding)
    }

    pub(super) fn parse_destination_unicode_sequence_for_current_font(
        &mut self,
        first_code: i32,
    ) -> crate::Result<String> {
        let encoding = {
            let state = self.current_state()?;
            self.effective_text_encoding(state)?
        };
        self.parse_destination_unicode_sequence_with_encoding(first_code, encoding)
    }

    fn parse_destination_unicode_sequence_with_encoding(
        &mut self,
        first_code: i32,
        encoding: RtfEncoding,
    ) -> crate::Result<String> {
        let skip_count = self.current_state()?.unicode_skip.max(0).cast_unsigned() as usize;
        let mut utf16 = super::unicode::UnicodeRun::default();
        let awaiting_fallback =
            self.collect_unicode_run(first_code, skip_count, &mut utf16, true)?;

        let mut fallback_skip = skip_count.saturating_mul(awaiting_fallback);
        let mut remainder = String::new();
        while fallback_skip > 0 && self.pos < self.tokens.len() {
            match self.tokens.get(self.pos) {
                Some(Token::Text(text)) => {
                    let count = text.chars().count();
                    if count <= fallback_skip {
                        fallback_skip -= count;
                    } else {
                        let tail = text.chars().skip(fallback_skip);
                        let additional = tail
                            .clone()
                            .map(char::len_utf8)
                            .try_fold(0usize, |total, length| total.checked_add(length))
                            .ok_or_else(|| {
                                crate::Error::MalformedDocument(
                                    "RTF Unicode fallback size overflow".to_string(),
                                )
                            })?;
                        let observed =
                            remainder.len().checked_add(additional).ok_or_else(|| {
                                crate::Error::MalformedDocument(
                                    "RTF Unicode fallback size overflow".to_string(),
                                )
                            })?;
                        if observed > MAX_TEXT_INTERMEDIATE_BYTES {
                            return Err(crate::Error::LimitExceeded {
                                resource: "RTF Unicode fallback text",
                                observed,
                                limit: MAX_TEXT_INTERMEDIATE_BYTES,
                            });
                        }
                        remainder.try_reserve_exact(additional).map_err(|_error| {
                            crate::Error::AllocationFailed {
                                resource: "RTF Unicode fallback text",
                                requested: observed,
                            }
                        })?;
                        remainder.extend(tail);
                        fallback_skip = 0;
                    }
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::Unicode(_))) | None => break,
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    fallback_skip = fallback_skip.saturating_sub(1);
                    self.pos += 1;
                },
                Some(
                    Token::OpenBrace | Token::CloseBrace | Token::Binary(_) | Token::Control(_),
                ) => {
                    // Only plain text and the finite control-symbol
                    // vocabulary can be a Unicode fallback character.  Leave
                    // active controls for the owning story parser instead of
                    // consuming them as fallback bytes.
                    break;
                },
            }
        }
        let mut decoded = self.decode_bounded_utf16(&utf16, "RTF destination Unicode")?;
        let fallback = self.decode_transport_text_strict_with_encoding(&remainder, encoding)?;
        let observed = decoded.len().checked_add(fallback.len()).ok_or_else(|| {
            crate::Error::MalformedDocument("RTF Unicode fallback size overflow".to_string())
        })?;
        if observed > MAX_TEXT_INTERMEDIATE_BYTES {
            return Err(crate::Error::LimitExceeded {
                resource: "RTF Unicode fallback text",
                observed,
                limit: MAX_TEXT_INTERMEDIATE_BYTES,
            });
        }
        decoded
            .try_reserve_exact(fallback.len())
            .map_err(|_error| crate::Error::AllocationFailed {
                resource: "RTF Unicode fallback text",
                requested: observed,
            })?;
        decoded.push_str(&fallback);
        Ok(decoded)
    }

    /// Parse footnote or endnote content.
    pub(super) fn parse_note(&mut self, is_footnote: bool) -> crate::Result<()> {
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
        if self.notes.len() >= super::super::super::section::MAX_NOTES {
            return Err(crate::Error::LimitExceeded {
                resource: "note count",
                observed: self.notes.len() + 1,
                limit: super::super::super::section::MAX_NOTES,
            });
        }
        self.current_note_buffer.clear();
        self.current_note_shapes.clear();
        self.current_note_shape_groups.clear();
        self.current_note_drawing_order.clear();
        self.current_note_story_events.clear();
        let mut first_formatting = None;
        let mut line_breaks = Vec::new();
        let mut reference = String::from(if is_footnote { "1" } else { "i" });
        let mut explicit_reference = false;
        self.current_note_text_tokens = None;
        let mut close_token = None;

        while let Some(token) = self.tokens.get(self.pos) {
            let origin = self.pos;
            let before = self.current_note_buffer.len();
            match token {
                Token::CloseBrace => {
                    close_token = Some(self.pos);
                    self.pos += 1;
                    break;
                },
                Token::OpenBrace => {
                    self.parse_note_group(&mut first_formatting, &mut line_breaks)?;
                },
                Token::Control(ControlWord::FootnoteNumber(n)) => {
                    self.pos += 1;
                    reference = n.to_string();
                    explicit_reference = true;
                },
                Token::Control(ControlWord::Tab) => {
                    self.pos += 1;
                    self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                        &mut first_formatting,
                        self.current_state()?.formatting,
                        &self.mixed_story_baselines,
                        self.token_offset(self.pos),
                    );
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
                Token::Control(ControlWord::Unicode(code)) => {
                    let decoded =
                        self.parse_destination_unicode_sequence_for_current_font(*code)?;
                    if !decoded.is_empty() {
                        self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                            &mut first_formatting,
                            self.current_state()?.formatting,
                            &self.mixed_story_baselines,
                            self.token_offset(self.pos),
                        );
                    }
                    self.current_note_buffer
                        .extend_from_slice(decoded.as_bytes());
                },
                Token::Control(control) if control_symbol_text(control).is_some() => {
                    self.pos += 1;
                    let value = control_symbol_text(control).unwrap_or_default();
                    if !value.is_empty() {
                        self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                            &mut first_formatting,
                            self.current_state()?.formatting,
                            &self.mixed_story_baselines,
                            self.token_offset(self.pos),
                        );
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
                Token::Text(text) => {
                    let decoded = self.decode_transport_text_for_current_font(text)?;
                    self.pos += 1;
                    if !decoded.is_empty() {
                        self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                            &mut first_formatting,
                            self.current_state()?.formatting,
                            &self.mixed_story_baselines,
                            self.token_offset(self.pos),
                        );
                    }
                    self.current_note_buffer
                        .extend_from_slice(decoded.as_bytes());
                },
                Token::Binary(_) => {
                    self.pos += 1;
                },
            }
            if self.current_note_buffer.len() != before {
                self.observe_note_text(origin);
            }
            if self.current_note_buffer.len() > super::super::super::section::MAX_NOTE_BODY_BYTES {
                return Err(crate::Error::LimitExceeded {
                    resource: "note text bytes",
                    observed: self.current_note_buffer.len(),
                    limit: crate::section::MAX_NOTE_BODY_BYTES,
                });
            }
        }

        if !is_footnote && !explicit_reference {
            reference = String::from("i");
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
        if aggregate > crate::section::MAX_NOTE_TEXT_TOTAL_BYTES {
            return Err(crate::Error::LimitExceeded {
                resource: "aggregate note text bytes",
                observed: aggregate,
                limit: crate::section::MAX_NOTE_TEXT_TOTAL_BYTES,
            });
        }
        note.validate()?;
        self.note_text_bytes = aggregate;
        let index = self.notes.len();
        self.record_note_source(index, close_token);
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
        line_breaks: &mut Vec<usize>,
    ) -> crate::Result<()> {
        self.reject_non_body_custom_xml_markup_group()?;
        if self.is_root_drawing_group() {
            return self.parse_group();
        }
        if matches!(
            self.tokens.get(self.pos + 1),
            Some(Token::Control(ControlWord::Field))
        ) {
            self.pos += 1;
            self.parse_field()?;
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
        if self.states.len() >= MAX_STORY_GROUP_DEPTH {
            return Err(crate::Error::MalformedDocument(
                "RTF note-story group nesting exceeds the safety limit".to_string(),
            ));
        }
        let state = self.current_state()?.clone();
        self.states.push(state);
        self.pos += 1;
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    self.states.pop();
                    return Ok(());
                },
                Some(Token::OpenBrace) => self.parse_note_group(first_formatting, line_breaks)?,
                Some(Token::Control(ControlWord::Tab)) => {
                    self.pos += 1;
                    self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                        first_formatting,
                        self.current_state()?.formatting,
                        &self.mixed_story_baselines,
                        self.token_offset(self.pos),
                    );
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
                Some(Token::Control(ControlWord::Unicode(code))) => {
                    let code = *code;
                    let decoded = self.parse_destination_unicode_sequence_for_current_font(code)?;
                    if !decoded.is_empty() {
                        self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                            first_formatting,
                            self.current_state()?.formatting,
                            &self.mixed_story_baselines,
                            self.token_offset(self.pos),
                        );
                    }
                    self.current_note_buffer
                        .extend_from_slice(decoded.as_bytes());
                },
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    let value = control_symbol_text(control).unwrap_or_default();
                    if !value.is_empty() {
                        self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                            first_formatting,
                            self.current_state()?.formatting,
                            &self.mixed_story_baselines,
                            self.token_offset(self.pos),
                        );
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
                Some(Token::Text(text)) => {
                    let decoded = self.decode_transport_text_for_current_font(text)?;
                    self.pos += 1;
                    if !decoded.is_empty() {
                        self.text_provenance.mixed_story_formatting |= observe_story_formatting(
                            first_formatting,
                            self.current_state()?.formatting,
                            &self.mixed_story_baselines,
                            self.token_offset(self.pos),
                        );
                    }
                    self.current_note_buffer
                        .extend_from_slice(decoded.as_bytes());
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
            if self.current_note_buffer.len() > super::super::super::section::MAX_NOTE_BODY_BYTES {
                self.states.pop();
                return Err(crate::Error::LimitExceeded {
                    resource: "note text bytes",
                    observed: self.current_note_buffer.len(),
                    limit: crate::section::MAX_NOTE_BODY_BYTES,
                });
            }
        }
    }
}
