pub(super) mod links;
mod review;
mod tables;
mod values;
use super::ceiling;
use super::{
    ControlWord, Cow, Destination, DrawingStoryCapture, FormFieldBuilder, ParsedBodyStoryEvent,
    Parser, SmallVec, Token, control_symbol_text, parser_classification_error,
    require_parameterless,
};

impl Parser<'_> {
    /// Parse field content.
    ///
    /// Fields in RTF have the format:
    /// {\field{\*\fldinst INSTRUCTION}{\fldrslt RESULT}}
    pub(super) fn parse_field(&mut self) -> crate::Result<()> {
        self.parse_field_with_deletion(
            super::deletions::Deletion::inherited(self.current_state()?),
            None,
        )
    }

    fn parse_field_with_deletion(
        &mut self,
        mut inherited: super::deletions::Deletion,
        parent: Option<&mut Vec<crate::review::DeletedRun>>,
    ) -> crate::Result<()> {
        ceiling::GROUP_NESTING_DEPTH.check(self.field_nesting_depth.saturating_add(1))?;
        self.field_nesting_depth += 1;
        let state = self.current_state()?;
        let field_format = state.formatting;
        let enclosing_destination = state.destination;
        let field_in_table = state.in_table;
        let table_level = state.table_nesting_level.max(1);
        let mut field_owner = match enclosing_destination {
            Destination::FieldResult => crate::FieldOwner::FieldResult,
            Destination::Header => crate::FieldOwner::Header,
            Destination::Footer => crate::FieldOwner::Footer,
            Destination::Footnote => crate::FieldOwner::Footnote,
            Destination::Endnote => crate::FieldOwner::Endnote,
            Destination::DocumentBody if field_in_table => {
                crate::FieldOwner::TableCell(table_level)
            },
            Destination::DocumentBody => crate::FieldOwner::Body,
            Destination::FontTable
            | Destination::ColorTable
            | Destination::StyleSheet
            | Destination::Info
            | Destination::Picture
            | Destination::Result
            | Destination::FieldInstruction
            | Destination::NestedTableProperties
            | Destination::Revision
            | Destination::Other => crate::FieldOwner::Other,
        };
        let field_position = match field_owner {
            crate::FieldOwner::FieldResult => self
                .field_drawing_captures
                .last()
                .map_or(0, |capture| capture.story_offset),
            crate::FieldOwner::Header | crate::FieldOwner::Footer => self.current_hf_story_offset,
            crate::FieldOwner::Footnote | crate::FieldOwner::Endnote => {
                self.current_note_buffer.len()
            },
            crate::FieldOwner::TableCell(1) => self.current_cell_text.len(),
            crate::FieldOwner::TableCell(level) => self
                .nested_table_builders
                .get(usize::from(level - 2))
                .map_or(0, |builder| builder.cell_text.len()),
            crate::FieldOwner::Body => self.body_text_len,
            crate::FieldOwner::Detached
            | crate::FieldOwner::FormField
            | crate::FieldOwner::Other => 0,
        };
        self.embedded_changes(self.pos.saturating_sub(1));
        let field_token = self.pos;
        self.pos += 1; // Skip \field
        let mut field_status = crate::FieldStatus::default();
        let mut field_status_seen = 0_u8;
        let mut saw_field_destination = false;

        let mut instruction = SmallVec::<[u8; 128]>::new();
        let mut result = SmallVec::<[u8; 128]>::new();
        let mut line_breaks = Vec::new();
        let mut deletions = Vec::new();
        let mut link: Option<links::Capture> = None;
        let mut keyword = 0;
        self.field_drawing_captures
            .push(DrawingStoryCapture::default());
        let mut form_field = None;
        let mut form = crate::model::provenance::FormSource::default();
        let mut data_field = None;
        let mut data_range = None;
        let mut grid = Vec::new();
        let mut in_instruction;
        let mut in_result;

        // A result can precede the instruction. Wait for its owner before
        // publishing nested fields, pictures or live link destinations.
        let mut deferred = Vec::new();
        let mut resume = None;
        let mut ready = false;
        loop {
            if let Some(end) = resume.take() {
                self.pos = end;
            }
            if !ready && matches!(self.tokens.get(self.pos), Some(Token::CloseBrace)) {
                ready = true;
                deferred.reverse();
            }
            if ready && let Some(result_at) = deferred.pop() {
                resume = Some(self.pos);
                self.pos = result_at;
            }
            let Some(token) = self.tokens.get(self.pos) else {
                break;
            };
            match token {
                Token::CloseBrace => {
                    // End of outer field group
                    break;
                },
                Token::Control(ControlWord::Unknown(_, _)) => {
                    let token = self.pos;
                    self.pos += 1;
                    self.preserve_unknown_control_in(token, crate::opaque::Context::Field)?;
                },
                Token::Control(control) => {
                    inherited.control(control);
                    let status_control = match control {
                        ControlWord::FieldDirty(parameter) => Some(("flddirty", parameter, 1_u8)),
                        ControlWord::FieldEdit(parameter) => Some(("fldedit", parameter, 2_u8)),
                        ControlWord::FieldLock(parameter) => Some(("fldlock", parameter, 4_u8)),
                        ControlWord::FieldPrivate(parameter) => Some(("fldpriv", parameter, 8_u8)),
                        _ => None,
                    };

                    if let Some((name, parameter, bit)) = status_control {
                        if saw_field_destination {
                            return Err(crate::Error::MalformedDocument(format!(
                                "RTF field state control \\{name} must precede field destinations"
                            )));
                        }
                        if parameter.is_some() {
                            return Err(crate::Error::MalformedDocument(format!(
                                "RTF field state control \\{name} does not accept a parameter"
                            )));
                        }
                        if field_status_seen & bit != 0 {
                            return Err(crate::Error::MalformedDocument(format!(
                                "duplicate RTF field state control \\{name}"
                            )));
                        }
                        field_status_seen |= bit;
                        match control {
                            ControlWord::FieldDirty(_) => field_status.dirty = true,
                            ControlWord::FieldEdit(_) => field_status.edited = true,
                            ControlWord::FieldLock(_) => field_status.locked = true,
                            ControlWord::FieldPrivate(_) => field_status.private = true,
                            _ => return Err(parser_classification_error()),
                        }
                    }
                    self.pos += 1;
                },
                Token::OpenBrace => {
                    self.reject_non_body_custom_xml_markup_group()?;
                    let is_status_control = |token: Option<&Token<'_>>| {
                        matches!(
                            token,
                            Some(Token::Control(
                                ControlWord::FieldDirty(_)
                                    | ControlWord::FieldEdit(_)
                                    | ControlWord::FieldLock(_)
                                    | ControlWord::FieldPrivate(_)
                            ))
                        )
                    };
                    let grouped_status = is_status_control(self.tokens.get(self.pos + 1))
                        || (matches!(
                            self.tokens.get(self.pos + 1),
                            Some(Token::Control(ControlWord::IgnorableDestination))
                        ) && is_status_control(self.tokens.get(self.pos + 2)));
                    if grouped_status {
                        return Err(crate::Error::MalformedDocument(
                            "RTF field state controls must occur directly in the field group"
                                .to_string(),
                        ));
                    }
                    saw_field_destination = true;
                    self.pos += 1;
                    // Check for fldinst or fldrslt
                    if self.pos < self.tokens.len() {
                        // Look for \*\fldinst or \fldrslt
                        let is_ignorable = matches!(
                            self.tokens.get(self.pos),
                            Some(Token::Control(ControlWord::IgnorableDestination))
                        );
                        if is_ignorable {
                            self.pos += 1;
                        }

                        if let Some(Token::Control(ControlWord::FieldInstruction)) =
                            self.tokens.get(self.pos)
                        {
                            self.pos += 1;
                            if !ready {
                                ready = true;
                                deferred.reverse();
                            }
                            in_instruction = true;
                            in_result = false;
                            if let Some(state) = self.states.last_mut() {
                                state.destination = Destination::FieldInstruction;
                            }
                        } else if let Some(Token::Control(ControlWord::FieldResult)) =
                            self.tokens.get(self.pos)
                        {
                            if !ready {
                                deferred.push(self.pos - 1 - usize::from(is_ignorable));
                                self.skip_until_close_brace()?;
                                continue;
                            }
                            self.pos += 1;
                            in_instruction = false;
                            in_result = true;
                            if let Some(link) = &mut link {
                                link.start(self, field_format)?;
                            }
                            if let Some(state) = self.states.last_mut() {
                                state.destination = Destination::FieldResult;
                            }
                        } else {
                            // Retain unknown field-owned groups without interpreting them.
                            self.preserve_unknown_destination_in(crate::opaque::Context::Field)?;
                            continue;
                        }

                        // Collect text until the destination's closing brace. Producers often
                        // wrap or split field instructions in formatting groups; those groups
                        // do not change the field-code text and must not discard it.
                        let mut scope = super::deletions::Scope::new(inherited);
                        let mut nested_depth = 0usize;
                        // Group depth, operand start and instruction start for
                        // each field embedded in the outer instruction.
                        let mut operands = Vec::<(usize, usize, Option<usize>)>::new();
                        let mut object_tail = None;
                        while let Some(token) = self.tokens.get(self.pos) {
                            let start = self.pos;
                            if let Some((end, resume_at)) = object_tail
                                && start == end
                            {
                                object_tail = None;
                                self.pos = resume_at;
                                continue;
                            }
                            if in_result
                                && matches!(token, Token::OpenBrace)
                                && !scope.current.active
                                && !inherited.active
                                && matches!(
                                    self.tokens.get(start + 1),
                                    Some(Token::Control(ControlWord::Object))
                                )
                            {
                                self.story_object(start);
                                // Hyperlinks already separate the visible result
                                // from their object's private destinations.
                                if link.is_none() && object_tail.is_none() {
                                    object_tail = self.enter_object_result()?;
                                    continue;
                                }
                            }
                            scope.observe(Some(token), nested_depth);
                            if in_result
                                && matches!(token, Token::Control(ControlWord::Revised(true)))
                            {
                                self.text_provenance.story_insertions += 1;
                            }
                            let before = if in_result {
                                result.len()
                            } else {
                                instruction.len()
                            };
                            match token {
                                Token::CloseBrace if nested_depth == 0 => {
                                    if in_result
                                        && let Some(link) = &mut link
                                        && link.empty_label(result.len())
                                    {
                                        link.empty(self.token_offset(self.pos));
                                    }
                                    self.pos += 1;
                                    break;
                                },
                                Token::CloseBrace => {
                                    // Instructions flatten nested fields. Read their decoded
                                    // operands before the cached result joins that text.
                                    if let Some((depth, _, code_start)) = operands.last_mut()
                                        && *depth + 1 == nested_depth
                                        && let Some(from) = code_start.take()
                                    {
                                        let code = instruction.get(from..).unwrap_or_default();
                                        self.text_provenance
                                            .nested_targets
                                            .extend(crate::bookmark::nested_target(code));
                                    }
                                    if operands.last().is_some_and(|o| o.0 == nested_depth) {
                                        operands.pop();
                                    }
                                    nested_depth -= 1;
                                    self.pos += 1;
                                },
                                Token::Text(text) => {
                                    let decoded = if in_result
                                        && !text.is_ascii()
                                        && let Some(font) =
                                            link.as_ref().and_then(|label| label.format.font)
                                    {
                                        let encoding = self.effective_text_encoding_for(
                                            font,
                                            self.current_state()?.encoding,
                                        )?;
                                        self.decode_transport_text_with_encoding(text, encoding)?
                                    } else {
                                        self.decode_transport_text(text)?
                                    };
                                    if in_instruction {
                                        instruction.extend_from_slice(decoded.as_bytes());
                                    } else if in_result {
                                        result.extend_from_slice(decoded.as_bytes());
                                    }
                                    self.pos += 1;
                                },
                                Token::Control(ControlWord::Unicode(first)) => {
                                    let decoded = self.parse_style_unicode(
                                        *first,
                                        self.current_state()?.unicode_skip.max(0),
                                    )?;
                                    if in_instruction {
                                        instruction.extend_from_slice(decoded.as_bytes());
                                    } else if in_result {
                                        result.extend_from_slice(decoded.as_bytes());
                                    }
                                },
                                Token::Control(ControlWord::UnicodeSkip(value)) => {
                                    self.current_state_mut()?.unicode_skip = (*value).max(0);
                                    self.pos += 1;
                                },
                                Token::Control(
                                    control @ (ControlWord::Par | ControlWord::Line),
                                ) if in_result => {
                                    if matches!(control, ControlWord::Line) {
                                        line_breaks.push(result.len());
                                    }
                                    result.push(b'\n');
                                    self.pos += 1;
                                },
                                Token::Control(ControlWord::Page(param)) if in_result => {
                                    require_parameterless(*param, "page")?;
                                    self.current_field_drawing_capture_mut()?.story_events.push(
                                        crate::StoryEvent::PageBreak(crate::PageBreak::new(
                                            result.len(),
                                        )),
                                    );
                                    self.pos += 1;
                                },
                                Token::Control(ControlWord::Tab) if in_result => {
                                    result.push(b'\t');
                                    self.pos += 1;
                                },
                                Token::Control(ControlWord::Unknown(_, _)) => {
                                    let token = self.pos;
                                    self.pos += 1;
                                    self.preserve_unknown_control_in(
                                        token,
                                        crate::opaque::Context::Field,
                                    )?;
                                },
                                Token::Control(control)
                                    if control_symbol_text(control).is_some() =>
                                {
                                    let decoded = control_symbol_text(control).unwrap_or_default();
                                    if in_instruction {
                                        instruction.extend_from_slice(decoded.as_bytes());
                                    } else if in_result {
                                        result.extend_from_slice(decoded.as_bytes());
                                    }
                                    self.pos += 1;
                                },
                                Token::OpenBrace
                                    if scope.current.active
                                        && matches!(
                                            self.nested_control_word(),
                                            Some(
                                                ControlWord::Object
                                                    | ControlWord::Picture
                                                    | ControlWord::Shape(_)
                                                    | ControlWord::ShapeGroup(_)
                                                    | ControlWord::ShapePicture(_)
                                                    | ControlWord::FormField
                                                    | ControlWord::DataField
                                            )
                                        ) =>
                                {
                                    self.mark_unknown_syntax()?;
                                    self.text_provenance.deleted_field_payloads += 1;
                                    self.skip_group()?;
                                    self.text_provenance.removed_field = true;
                                },
                                Token::OpenBrace
                                    if in_result
                                        && self.is_story_math()
                                        && !link
                                            .as_ref()
                                            .is_some_and(links::Capture::object_metadata) =>
                                {
                                    if let Some(link) = &mut link {
                                        link.math();
                                    }
                                    self.scoped_math(
                                        result.len(),
                                        "field result",
                                        scope.current.active,
                                    )?;
                                    continue;
                                },
                                Token::OpenBrace if in_result && self.is_root_drawing_group() => {
                                    let capture = self.current_field_drawing_capture_mut()?;
                                    capture.story_offset = result.len();
                                    capture.link_hidden = link.as_ref().map(links::Capture::hidden);
                                    capture.deleted = scope.current.active;
                                    self.parse_group()?;
                                    if let Some(link) = &mut link {
                                        link.drawing(self.current_field_drawing_capture_mut()?);
                                    }
                                },
                                Token::OpenBrace
                                    if in_result
                                        && (matches!(
                                            self.tokens.get(self.pos + 1),
                                            Some(Token::Control(ControlWord::Picture))
                                        ) || form_field.is_some()
                                            && links::destination(
                                                self.tokens.get(self.pos + 1),
                                            )
                                            || link
                                                .as_mut()
                                                .is_some_and(|l| l.skip_group(self))) =>
                                {
                                    // The destination has its own text. Retain its unknown
                                    // controls without giving the label any of its ranges.
                                    self.text_provenance.discarded_field_result_controls = true;
                                    let start = self.pos;
                                    self.skip_group()?;
                                    for token in start..self.pos {
                                        if matches!(
                                            self.tokens.get(token),
                                            Some(Token::Control(ControlWord::Unknown(_, _)))
                                        ) {
                                            self.preserve_unknown_control_in(
                                                token,
                                                crate::opaque::Context::Field,
                                            )?;
                                        }
                                    }
                                },
                                Token::OpenBrace if self.is_custom_xml_markup_group() => {
                                    return Err(crate::Error::MalformedDocument(
                                        "RTF custom XML markup destinations are supported only in the main body story"
                                            .to_string(),
                                    ));
                                },
                                Token::OpenBrace if in_instruction => {
                                    let destination = match (
                                        self.tokens.get(self.pos + 1),
                                        self.tokens.get(self.pos + 2),
                                    ) {
                                        (
                                            Some(Token::Control(ControlWord::IgnorableDestination)),
                                            Some(Token::Control(control)),
                                        )
                                        | (Some(Token::Control(control)), _) => Some(control),
                                        _ => None,
                                    };
                                    match destination {
                                        Some(
                                            ControlWord::BookmarkStart | ControlWord::BookmarkEnd,
                                        ) if matches!(
                                            self.tokens.get(self.pos + 1),
                                            Some(Token::Control(ControlWord::IgnorableDestination))
                                        ) =>
                                        {
                                            // Word places form-field bookmark starts inside
                                            // fldinst formatting groups. Their names are
                                            // destination metadata, never instruction text.
                                            self.pos += 1;
                                            if enclosing_destination == Destination::DocumentBody
                                                && !field_in_table
                                            {
                                                self.parse_bookmark_destination()?;
                                            } else {
                                                // The bookmark model owns body offsets only.
                                                self.preserve_unknown_destination_in(
                                                    crate::opaque::Context::Field,
                                                )?;
                                            }
                                        },
                                        Some(ControlWord::FormField) => {
                                            if form_field.is_some() {
                                                return Err(crate::Error::MalformedDocument(
                                                    "RTF field contains multiple formfield destinations"
                                                        .to_string(),
                                                ));
                                            }
                                            form.destination = start;
                                            form_field = Some(self.parse_form_field_destination()?);
                                        },
                                        Some(ControlWord::DataField) => {
                                            if data_field.is_some() {
                                                return Err(crate::Error::MalformedDocument(
                                                    "RTF field contains multiple datafield destinations"
                                                        .to_string(),
                                                ));
                                            }
                                            data_field = Some(self.parse_data_field_destination()?);
                                            data_range = self.token_bytes(&(start..self.pos));
                                        },
                                        Some(ControlWord::Unknown(_, _))
                                            if matches!(
                                                self.tokens.get(self.pos + 1),
                                                Some(Token::Control(
                                                    ControlWord::IgnorableDestination
                                                ))
                                            ) =>
                                        {
                                            self.pos += 1;
                                            self.preserve_unknown_destination_in(
                                                crate::opaque::Context::Field,
                                            )?;
                                        },
                                        _ => {
                                            nested_depth =
                                                nested_depth.checked_add(1).ok_or_else(|| {
                                                    ceiling::GROUP_NESTING_DEPTH
                                                        .exceeded(usize::MAX)
                                                })?;
                                            if matches!(destination, Some(ControlWord::Field)) {
                                                operands.push((nested_depth, before, None));
                                            } else if matches!(
                                                destination,
                                                Some(ControlWord::FieldInstruction)
                                            ) && let Some((depth, _, code)) =
                                                operands.last_mut()
                                                && *depth + 1 == nested_depth
                                            {
                                                *code = Some(before);
                                            }
                                            self.pos += 1;
                                        },
                                    }
                                },
                                Token::OpenBrace
                                    if matches!(
                                        self.tokens.get(self.pos + 1),
                                        Some(Token::Control(ControlWord::Field))
                                    ) =>
                                {
                                    self.current_field_drawing_capture_mut()?.story_offset =
                                        result.len();
                                    self.pos += 1;
                                    // The nested field inherits the label run at its
                                    // position, which may have reset the outer \v.
                                    let state = self.current_state_mut()?;
                                    let saved =
                                        (state.formatting.hidden, state.explicit_visibility);
                                    if let Some(link) = &link {
                                        state.formatting.hidden = link.hidden();
                                        state.explicit_visibility = true;
                                    }
                                    self.parse_field_with_deletion(
                                        scope.current,
                                        Some(&mut deletions),
                                    )?;
                                    let state = self.current_state_mut()?;
                                    (state.formatting.hidden, state.explicit_visibility) = saved;
                                    self.skip_until_close_brace()?;
                                },
                                Token::OpenBrace => {
                                    nested_depth =
                                        nested_depth.checked_add(1).ok_or_else(|| {
                                            ceiling::GROUP_NESTING_DEPTH.exceeded(usize::MAX)
                                        })?;
                                    self.pos += 1;
                                },
                                Token::Control(_) | Token::Binary(_) => {
                                    if in_result {
                                        self.text_provenance.discarded_field_result_controls = true;
                                        tables::boundary(&mut grid, token, result.len())?;
                                    }
                                    self.pos += 1;
                                },
                            }
                            if in_instruction && scope.current.active && instruction.len() > before
                            {
                                self.text_provenance.removed_field = true;
                                let operand = operands.last().copied();
                                let from = operand.and_then(|o| o.2).unwrap_or_default();
                                let removed = !inherited.active
                                    && instruction
                                        .get(from..before)
                                        .is_some_and(|s| s.trim_ascii().is_empty())
                                    && instruction
                                        .get(before..)
                                        .is_some_and(|s| !s.trim_ascii().is_empty());
                                instruction.truncate(before);
                                if removed {
                                    if let Some((depth, start, Some(_))) = operand {
                                        // The cache of a deleted operand is not part of
                                        // the outer address, even when it precedes its code.
                                        operands.pop();
                                        instruction.truncate(start);
                                        while nested_depth >= depth {
                                            self.skip_until_close_brace()?;
                                            scope.observe(Some(&Token::CloseBrace), nested_depth);
                                            nested_depth -= 1;
                                        }
                                    } else if operand.is_none() {
                                        inherited = scope.current;
                                    }
                                }
                            }
                            if in_instruction && keyword < 9 {
                                links::keyword(
                                    &mut keyword,
                                    &mut link,
                                    instruction.get(before..).unwrap_or_default(),
                                );
                            }
                            if in_result && scope.current.active && result.len() > before {
                                if !link.as_ref().is_some_and(links::Capture::object_metadata) {
                                    let events = self
                                        .current_field_drawing_capture_mut()?
                                        .story_events
                                        .len();
                                    let mut deletion = scope.current;
                                    if let Some(link) = &link {
                                        deletion.format = link.format;
                                    }
                                    let text = std::str::from_utf8(
                                        result
                                            .get(before..)
                                            .ok_or_else(parser_classification_error)?,
                                    )
                                    .map_err(|_| parser_classification_error())?;
                                    deletion.record(
                                        &mut deletions,
                                        before,
                                        events,
                                        &self.text_provenance,
                                        text,
                                    );
                                }
                                result.truncate(before);
                                if line_breaks.last() == Some(&before) {
                                    line_breaks.pop();
                                }
                            }
                            if let Some(link) = &mut link {
                                let after = if in_result {
                                    result.len()
                                } else {
                                    instruction.len()
                                };
                                link.observe(self, start, in_result, before, after);
                                if in_result && after > before && link.object_metadata() {
                                    result.truncate(before);
                                    if line_breaks.last() == Some(&before) {
                                        line_breaks.pop();
                                    }
                                }
                            }
                            if in_result && result.len() > before && form_field.is_some() {
                                if let Some(last) = form.text.last_mut().filter(|r| r.end == start)
                                {
                                    last.end = self.pos;
                                } else {
                                    form.text.push(start..self.pos);
                                }
                            }
                            let longest = instruction.len().max(result.len());
                            ceiling::FORM_FIELD_INSTRUCTION_OR_RESULT_BYTES.check(longest)?;
                        }
                    }
                },
                Token::Text(_) | Token::Binary(_) => {
                    self.pos += 1;
                },
            }
        }

        let result_text = std::str::from_utf8(&result).map_err(|_err| {
            crate::Error::MalformedDocument("RTF field result is not valid UTF-8".to_string())
        })?;
        let field_drawings = self.field_drawing_captures.pop().ok_or_else(|| {
            crate::Error::MalformedDocument("RTF field drawing capture stack underflow".to_string())
        })?;

        // A deleted field has no current target or instruction. Its cached
        // words belong to the surrounding change at the field's anchor.
        if inherited.active {
            self.current_state_mut()?.destination = enclosing_destination;
            self.field_nesting_depth -= 1;
            if field_owner == crate::FieldOwner::Body
                && self.current_state()?.revision_type.is_none()
                && let Some(open) = field_token.checked_sub(1)
                && matches!(self.tokens.get(open), Some(Token::OpenBrace))
            {
                self.text_provenance
                    .deleted_body_fields
                    .push(open..self.pos + 1);
            }
            return self.removed_field(inherited, deletions, field_position, parent);
        }

        // Create the generic field record if we have an instruction.
        if !instruction.is_empty()
            && let Ok(inst_str) = std::str::from_utf8(&instruction)
        {
            // Allocate instruction in arena first
            let inst_alloc = self.arena.alloc_str(inst_str);

            // Parse field type from allocated instruction
            let parsed = crate::field::parse_field_code(inst_alloc);
            let mut field = crate::Field::from_instruction(inst_alloc, &parsed);
            field.instruction = Cow::Borrowed(inst_alloc);
            field.status = field_status;

            // Add result if available
            if !result.is_empty()
                && let Ok(res_str) = std::str::from_utf8(&result)
            {
                let res_alloc = self.arena.alloc_str(res_str);
                field.result = Cow::Borrowed(res_alloc);
            }

            field.shapes = field_drawings.shapes;
            field.shape_groups = field_drawings.shape_groups;
            field.drawing_order = field_drawings.drawing_order;
            field.result_events = field_drawings.story_events;
            if form_field.is_some() {
                form.field = Some(self.fields.len());
                field_owner = crate::FieldOwner::FormField;
            }
            let field_position =
                if field_owner == crate::FieldOwner::Body && self.field_starts_row()? {
                    field_owner = crate::FieldOwner::TableCell(1);
                    0
                } else {
                    field_position
                };
            field.owner = field_owner;
            field.position = field_position;
            field.range_end = field_position;
            field.validate()?;
            let field_safety = match &parsed {
                crate::field::ParsedFieldCode::Hyperlink(code) => {
                    crate::validation::classify_link(code)
                },
                _ => crate::validation::classify_field(&field),
            };

            ceiling::GENERIC_FIELD_COUNT.check(self.fields.len() + 1)?;
            let field_index = self.fields.len();
            self.store_deletions(crate::review::DeletionStory::Field(field_index), deletions);
            if field.owner == crate::FieldOwner::Body && !grid.is_empty() {
                self.text_provenance.field_tables.push((field_index, grid));
            }
            if let crate::field::ParsedFieldCode::Hyperlink(code) = &parsed
                && let Some(mut link) = link
            {
                if let Some((range, data)) = data_range.zip(data_field.as_deref()) {
                    link.cache(range, data, code);
                }
                link.finish(field_index, self, field.owner);
            }
            if field_format != Default::default() {
                self.text_provenance
                    .field_formats
                    .insert(field_index, field_format);
            }
            if !line_breaks.is_empty() {
                self.text_provenance
                    .field_lines
                    .insert(field_index, line_breaks);
            }
            self.text_provenance.field_ends.push(self.pos);
            self.fields.push(field);
            self.field_safety.push(field_safety);
            let story_field = crate::StoryField {
                field_index,
                position: field_position,
            };
            match field_owner {
                crate::FieldOwner::Body => self.body_story_events.push(
                    ParsedBodyStoryEvent::Resolved(crate::BodyStoryEvent::Field(field_index)),
                ),
                crate::FieldOwner::Header | crate::FieldOwner::Footer => self
                    .current_hf_story_events
                    .push(crate::StoryEvent::Field(story_field)),
                crate::FieldOwner::Footnote | crate::FieldOwner::Endnote => self
                    .current_note_story_events
                    .push(crate::StoryEvent::Field(story_field)),
                crate::FieldOwner::TableCell(1) => self
                    .current_cell_story_events
                    .push(crate::CellStoryEvent::Field(story_field)),
                crate::FieldOwner::TableCell(level) => self
                    .ensure_nested_builder(level)?
                    .cell_story_events
                    .push(crate::CellStoryEvent::Field(story_field)),
                crate::FieldOwner::FieldResult => self
                    .field_drawing_captures
                    .last_mut()
                    .ok_or_else(|| {
                        crate::Error::MalformedDocument(
                            "RTF nested field lacks a parent result story".to_string(),
                        )
                    })?
                    .story_events
                    .push(crate::StoryEvent::Field(story_field)),
                crate::FieldOwner::Detached
                | crate::FieldOwner::FormField
                | crate::FieldOwner::Other => {},
            }
        }

        self.current_state_mut()?.destination = enclosing_destination;
        if form_field.is_some() && !result_text.is_empty() {
            self.append_semantic_text(result_text)?;
        }

        if let Some(builder) = form_field {
            ceiling::FORM_FIELD_COUNT.check(self.form_fields.len() + 1)?;
            let field_type = builder.field_type.ok_or_else(|| {
                crate::Error::MalformedDocument(
                    "RTF formfield destination is missing fftype".to_string(),
                )
            })?;
            let to_cow = |value: Option<String>| {
                value.map(|text| Cow::Borrowed(self.arena.alloc_str(&text)))
            };
            // The range counts body text. Cells, headers, footers, notes and
            // other field results keep only the position in their own text.
            let other_story = enclosing_destination != Destination::DocumentBody;
            let outside_body = field_in_table || other_story;
            let form_field = super::super::super::form_field::FormField {
                field_type,
                text_type: builder.text_type,
                name: to_cow(builder.name),
                max_length: builder.max_length,
                format: to_cow(builder.format),
                default_text: to_cow(builder.default_text),
                default_result: builder.default_result,
                result: builder.result,
                half_point_size: builder.half_point_size,
                protected: builder.protected.unwrap_or(false),
                calculate_on_exit: builder.calculate_on_exit.unwrap_or(false),
                size_automatically: builder.size_automatically.unwrap_or(false),
                own_help: builder.own_help.unwrap_or(false),
                own_status: builder.own_status.unwrap_or(false),
                help_text: to_cow(builder.help_text),
                status_text: to_cow(builder.status_text),
                entry_macro: to_cow(builder.entry_macro),
                exit_macro: to_cow(builder.exit_macro),
                list_entries: builder
                    .list_entries
                    .into_iter()
                    .map(|text| Cow::Borrowed(self.arena.alloc_str(&text)))
                    .collect(),
                has_list_box: builder.has_list_box.unwrap_or(false),
                data: Cow::Borrowed(
                    self.arena
                        .alloc_slice_copy(data_field.as_deref().unwrap_or_default()),
                ),
                result_text: Cow::Borrowed(self.arena.alloc_str(if outside_body {
                    ""
                } else {
                    result_text
                })),
                position: field_position,
                range_end: if outside_body {
                    field_position
                } else {
                    self.body_text_len
                },
            };
            form_field.validate()?;
            let added = form_field
                .text_bytes()
                .ok_or_else(|| ceiling::FORM_FIELD_AGGREGATE_TEXT.exceeded(usize::MAX))?;
            self.form_field_text_bytes = self
                .form_field_text_bytes
                .checked_add(added)
                .ok_or_else(|| ceiling::FORM_FIELD_AGGREGATE_TEXT.exceeded(usize::MAX))?;
            ceiling::FORM_FIELD_AGGREGATE_TEXT.check(self.form_field_text_bytes)?;
            let index = self.form_fields.len();
            self.text_provenance.forms.push(form);
            self.form_fields.push(form_field);
            self.form_field_statuses.push(field_status);
            if !other_story {
                self.body_story_events.push(ParsedBodyStoryEvent::Resolved(
                    crate::BodyStoryEvent::FormFieldStart(index),
                ));
                self.body_story_events.push(ParsedBodyStoryEvent::Resolved(
                    crate::BodyStoryEvent::FormFieldEnd(index),
                ));
            }
        } else if data_field.is_some() {
            // Data fields attached to non-form fields are inert legacy payloads and
            // are intentionally not exposed as executable/external content.
        }

        self.field_nesting_depth -= 1;
        Ok(())
    }
}
