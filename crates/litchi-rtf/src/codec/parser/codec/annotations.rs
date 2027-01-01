use super::ceiling;
use super::{
    ControlWord, Cow, HashMap, MAX_ANNOTATIONS, ParsedBodyStoryEvent, Parser, Token,
    control_symbol_text, require_parameterless,
};

impl Parser<'_> {
    pub(super) fn parse_annotation_range_marker(&mut self, is_start: bool) -> crate::Result<()> {
        let value = self.parse_ignorable_text_destination()?;
        let reference = value.trim().parse::<i32>().map_err(|_err| {
            crate::Error::MalformedDocument(
                "RTF annotation range reference must be a signed integer".to_string(),
            )
        })?;
        if !self.annotation_ranges.contains_key(&reference)
            && self.annotation_ranges.len() >= MAX_ANNOTATIONS
        {
            return Err(ceiling::ANNOTATION_RANGE_COUNT.exceeded(self.annotation_ranges.len() + 1));
        }
        if is_start {
            if self.annotation_ranges.contains_key(&reference) {
                return Err(crate::Error::MalformedDocument(
                    "duplicate RTF annotation range start".to_string(),
                ));
            }
            self.annotation_ranges
                .insert(reference, (self.body_text_len, None));
            self.body_story_events
                .push(ParsedBodyStoryEvent::AnnotationStart(reference));
        } else {
            let range = self.annotation_ranges.get_mut(&reference).ok_or_else(|| {
                crate::Error::MalformedDocument(
                    "RTF annotation range end has no matching start".to_string(),
                )
            })?;
            if range.1.is_some() {
                return Err(crate::Error::MalformedDocument(
                    "duplicate RTF annotation range end".to_string(),
                ));
            }
            range.1 = Some(self.body_text_len);
            self.body_story_events
                .push(ParsedBodyStoryEvent::AnnotationEnd(reference));
        }
        Ok(())
    }

    pub(super) fn parse_annotation_destination(&mut self) -> crate::Result<()> {
        ceiling::ANNOTATION_COUNT.check(self.annotations.len() + 1)?;
        if !self.pending_annotation.mark {
            return Err(crate::Error::MalformedDocument(
                "RTF annotation destination requires a preceding chatn marker".to_string(),
            ));
        }
        let removed = self.pending_annotation.deleted
            || self.current_state()?.revision_type == Some(crate::RevisionType::Deletion);
        self.pending_annotation.mark = false;
        self.pos += 2; // ignorable marker and annotation destination
        let mut reference = None;
        let mut date = None;
        let mut parent_id = None;
        let mut icon = None;
        let mut time = None;
        let mut text = String::new();
        let mut shapes = Vec::new();
        let mut shape_groups = Vec::new();
        let mut drawing_order = Vec::new();
        let mut story_events = Vec::new();
        let mut depth = 1usize;
        let mut scopes = Vec::new();
        let mut deletion = super::deletions::Deletion::default();
        let mut deletions = Vec::new();
        let mut text_tokens: Option<std::ops::Range<usize>> = None;
        let mut origin = self.pos;
        let mut observed_len = 0usize;
        while self.pos < self.tokens.len() && depth > 0 {
            if deletion.active && text.len() != observed_len {
                deletion.record(
                    &mut deletions,
                    observed_len,
                    story_events.len(),
                    &self.text_provenance,
                    text.get(observed_len..)
                        .ok_or_else(super::parser_classification_error)?,
                );
                text.truncate(observed_len);
            }
            if text.len() != observed_len {
                super::provenance::extend(&mut text_tokens, origin, self.pos);
            }
            origin = self.pos;
            observed_len = text.len();
            if matches!(self.tokens.get(self.pos), Some(Token::OpenBrace))
                && self.skip_removed_field(removed || deletion.active)?
            {
                continue;
            }
            match self.tokens.get(self.pos) {
                Some(Token::OpenBrace) => {
                    if self.take_story_object(removed || deletion.active)? {
                        continue;
                    }
                    if self.is_story_math() {
                        self.scoped_math(text.len(), "comment", removed || deletion.active)?;
                        continue;
                    }
                    if !removed
                        && !deletion.active
                        && self.story_picture(
                            crate::picture::Owner::Comment(self.annotations.len()),
                            text.len(),
                            0,
                        )?
                    {
                        continue;
                    }
                    if self.is_root_drawing_group() {
                        let order_start = drawing_order.len();
                        self.parse_story_drawing_group(
                            text.len(),
                            &mut shapes,
                            &mut shape_groups,
                            &mut drawing_order,
                        )?;
                        let added = drawing_order.get(order_start..).ok_or_else(|| {
                            crate::Error::ParserError(
                                "RTF annotation drawing order shrank during parsing".to_string(),
                            )
                        })?;
                        story_events.extend(added.iter().copied().map(crate::StoryEvent::Drawing));
                        continue;
                    }
                    let nested =
                        match (self.tokens.get(self.pos + 1), self.tokens.get(self.pos + 2)) {
                            (
                                Some(Token::Control(ControlWord::IgnorableDestination)),
                                Some(Token::Control(control)),
                            ) => Some(*control),
                            _ => None,
                        };
                    match nested {
                        Some(ControlWord::AnnotationReference) => {
                            if reference.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "duplicate RTF annotation reference".to_string(),
                                ));
                            }
                            let value = self.parse_nested_annotation_value()?;
                            reference = Some(value.trim().parse::<i32>().map_err(|_err| {
                                crate::Error::MalformedDocument(
                                    "RTF annotation reference must be a signed integer".to_string(),
                                )
                            })?);
                        },
                        Some(ControlWord::AnnotationDate) => {
                            if date.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "duplicate RTF annotation date".to_string(),
                                ));
                            }
                            date = Some(self.parse_nested_annotation_value()?);
                        },
                        Some(ControlWord::AnnotationParent) => {
                            if parent_id.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "duplicate RTF annotation parent".to_string(),
                                ));
                            }
                            parent_id = Some(self.parse_nested_annotation_value()?);
                        },
                        Some(ControlWord::AnnotationIcon) => {
                            if icon.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "duplicate RTF annotation icon".to_string(),
                                ));
                            }
                            icon = Some(self.parse_nested_annotation_value()?);
                        },
                        Some(ControlWord::AnnotationTime) => {
                            if time.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "duplicate RTF annotation time".to_string(),
                                ));
                            }
                            time = Some(self.parse_nested_annotation_value()?);
                        },
                        Some(control) if Self::forbidden_annotation_control(&control) => {
                            return Err(crate::Error::MalformedDocument(
                                "RTF annotation body cannot contain active data".to_string(),
                            ));
                        },
                        Some(_) => {
                            // The annotation model does not retain arbitrary
                            // nested destinations.  Mark the skipped group so
                            // sanitization cannot claim complete coverage for
                            // hidden fields, links, objects, or metadata.
                            self.mark_unknown_syntax()?;
                            self.skip_group()?;
                        },
                        _ => {
                            let state = self.current_state()?;
                            scopes.push((state.formatting.font_ref, state.unicode_skip, deletion));
                            depth += 1;
                            self.pos += 1;
                        },
                    }
                    continue;
                },
                Some(Token::CloseBrace) => {
                    depth -= 1;
                    if let Some((font, skip, inherited)) = scopes.pop() {
                        deletion = inherited;
                        let state = self.current_state_mut()?;
                        state.formatting.font_ref = font;
                        state.unicode_skip = skip;
                    }
                },
                Some(Token::Control(
                    control @ (ControlWord::FontNumber(_) | ControlWord::Plain),
                )) => {
                    self.apply_control_word(control)?;
                },
                Some(Token::Text(_) | Token::Control(ControlWord::Unicode(_))) => {
                    let decoded = self.parse_story_text_run()?;
                    let observed = text
                        .len()
                        .checked_add(decoded.len())
                        .ok_or_else(|| ceiling::ANNOTATION_TEXT.exceeded(usize::MAX))?;
                    ceiling::ANNOTATION_TEXT.check(observed)?;
                    text.try_reserve_exact(decoded.len()).map_err(|_error| {
                        crate::Error::AllocationFailed {
                            resource: "RTF annotation text",
                            requested: observed,
                        }
                    })?;
                    text.push_str(&decoded);
                    continue;
                },
                Some(Token::Control(ControlWord::UnicodeSkip(count))) => {
                    self.current_state_mut()?.unicode_skip = (*count).max(0);
                },
                Some(Token::Control(control @ (ControlWord::Par | ControlWord::Line))) => {
                    self.text_provenance.flattened_story_paragraphs |=
                        matches!(control, ControlWord::Line);
                    text.push('\n');
                },
                Some(Token::Control(ControlWord::Page(param))) => {
                    require_parameterless(*param, "page")?;
                    story_events.push(crate::StoryEvent::PageBreak(crate::PageBreak::new(
                        text.len(),
                    )));
                },
                Some(Token::Control(ControlWord::Tab)) => text.push('\t'),
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    text.push_str(control_symbol_text(control).unwrap_or_default());
                },
                Some(Token::Control(control)) if Self::forbidden_annotation_control(control) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF annotation body cannot contain active data".to_string(),
                    ));
                },
                Some(Token::Control(
                    ControlWord::Superscript(_)
                    | ControlWord::Subscript(_)
                    | ControlWord::NoSuperSub(_)
                    | ControlWord::BaselineUp(_)
                    | ControlWord::BaselineDown(_)
                    | ControlWord::AssociatedBaselineUp(_)
                    | ControlWord::AssociatedBaselineDown(_),
                )) => {
                    return Err(crate::Error::UnsupportedContent(
                        "character baseline formatting in annotation text",
                    ));
                },
                Some(Token::Control(control)) => {
                    if matches!(control, ControlWord::Revised(true)) {
                        self.text_provenance.story_insertions += 1;
                    }
                    deletion.control(control);
                    self.mark_unknown_syntax()?;
                },
                Some(Token::Binary(_)) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF annotation body cannot contain binary data".to_string(),
                    ));
                },
                _ => {},
            }
            self.pos += 1;
            ceiling::ANNOTATION_TEXT.check(text.len())?;
        }
        if depth != 0 {
            return Err(crate::Error::UnexpectedEof);
        }
        if text.len() != observed_len {
            super::provenance::extend(&mut text_tokens, origin, self.pos);
        }
        // The loop consumed the destination's closing brace last.
        let close_token = self.pos.checked_sub(1);

        let has_reference = reference.is_some();
        let id = reference.unwrap_or(0);
        if has_reference
            && self
                .annotations
                .iter()
                .any(|annotation| annotation.has_reference && annotation.id == id)
        {
            return Err(crate::Error::MalformedDocument(
                "duplicate RTF annotation reference".to_string(),
            ));
        }
        let (position, range_end) = match self.annotation_ranges.remove(&id) {
            Some((start, Some(end))) if start <= end => (start, end),
            Some((_start, None)) => {
                return Err(crate::Error::MalformedDocument(
                    "RTF annotation range has no matching end".to_string(),
                ));
            },
            Some(_) => {
                return Err(crate::Error::MalformedDocument(
                    "RTF annotation range end precedes its start".to_string(),
                ));
            },
            None => (self.body_text_len, self.body_text_len),
        };
        if removed {
            self.pending_annotation = Default::default();
            self.text_provenance.removed_comment = true;
            return Ok(());
        }
        let annotation = super::super::super::annotation::Annotation {
            annotation_type: super::super::super::annotation::AnnotationType::Comment,
            id,
            has_reference,
            author: Cow::Owned(self.pending_annotation.author.take().unwrap_or_default()),
            initials: Cow::Owned(self.pending_annotation.initials.take().unwrap_or_default()),
            date: date.map(Cow::Owned),
            text: Cow::Owned(text.trim_end_matches(['\r', '\n']).to_string()),
            shapes,
            shape_groups,
            drawing_order,
            story_events,
            position,
            range_end,
            parent_id: parent_id.map(Cow::Owned),
            icon: icon.map(Cow::Owned),
            time: time.map(Cow::Owned),
        };
        annotation.validate()?;
        let index = self.annotations.len();
        if self.current_state()?.in_table {
            self.text_provenance.cell_annotations.push(index);
        }
        self.store_deletions(crate::review::DeletionStory::Comment(index), deletions);
        self.record_annotation_source(index, text_tokens, close_token);
        self.annotations.push(annotation);
        if !has_reference {
            self.body_story_events.push(ParsedBodyStoryEvent::Resolved(
                crate::BodyStoryEvent::AnnotationStart(index),
            ));
            self.body_story_events.push(ParsedBodyStoryEvent::Resolved(
                crate::BodyStoryEvent::AnnotationEnd(index),
            ));
        }
        Ok(())
    }

    pub(super) fn parse_nested_annotation_value(&mut self) -> crate::Result<String> {
        self.pos += 3; // opening brace, ignorable marker, destination
        let mut value = String::new();
        let mut depth = 1usize;
        while self.pos < self.tokens.len() && depth > 0 {
            match self.tokens.get(self.pos) {
                Some(Token::OpenBrace) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF annotation metadata cannot contain nested groups".to_string(),
                    ));
                },
                Some(Token::CloseBrace) => depth -= 1,
                Some(Token::Text(text)) => value.push_str(&self.decode_transport_text(text)?),
                Some(Token::Control(ControlWord::Unicode(code))) => {
                    value.push_str(&self.parse_navigation_unicode_sequence(*code)?);
                    continue;
                },
                Some(Token::Control(ControlWord::UnicodeSkip(count))) => {
                    self.current_state_mut()?.unicode_skip = (*count).max(0);
                },
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    value.push_str(control_symbol_text(control).unwrap_or_default());
                },
                Some(Token::Binary(_) | Token::Control(_)) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF annotation metadata contains active or invalid controls".to_string(),
                    ));
                },
                None => break,
            }
            self.pos += 1;
            ceiling::ANNOTATION_METADATA.check(value.len())?;
        }
        if depth != 0 {
            return Err(crate::Error::UnexpectedEof);
        }
        Ok(value.trim_end_matches(['\r', '\n']).to_string())
    }

    pub(super) fn forbidden_annotation_control(control: &ControlWord<'_>) -> bool {
        matches!(
            control,
            ControlWord::Field
                | ControlWord::FieldInstruction
                | ControlWord::FieldResult
                | ControlWord::Object
                | ControlWord::Result
                | ControlWord::Picture
                | ControlWord::Shape(_)
                | ControlWord::ShapeGroup(_)
                | ControlWord::DocumentVariable
                | ControlWord::UserProperties
                | ControlWord::Annotation
                | ControlWord::Footnote
                | ControlWord::Endnote
        )
    }

    pub(super) fn finalize_annotations(&self) -> crate::Result<()> {
        if !self.annotation_ranges.is_empty() {
            return Err(crate::Error::MalformedDocument(
                "RTF document contains an orphan annotation range".to_string(),
            ));
        }
        if !self.pending_annotation.is_empty() {
            return Err(crate::Error::MalformedDocument(
                "RTF document contains orphan annotation metadata".to_string(),
            ));
        }
        Ok(())
    }

    pub(super) fn finalize_body_story_events(
        &mut self,
    ) -> crate::Result<Vec<crate::BodyStoryEvent>> {
        let annotation_indices: HashMap<i32, usize> = self
            .annotations
            .iter()
            .enumerate()
            .filter(|(_, annotation)| annotation.has_reference)
            .map(|(index, annotation)| (annotation.id, index))
            .collect();
        let mut output = Vec::with_capacity(self.body_story_events.len());
        for (ordinal, event) in self.body_story_events.drain(..).enumerate() {
            let resolved = match event {
                ParsedBodyStoryEvent::TableStart(index) => {
                    self.text_provenance
                        .table_order
                        .insert(index, (output.len(), ordinal));
                    continue;
                },
                ParsedBodyStoryEvent::DirectPicture(index) => {
                    self.text_provenance
                        .picture_order
                        .insert(index, (output.len(), ordinal));
                    continue;
                },
                ParsedBodyStoryEvent::Resolved(resolved_event) => resolved_event,
                // All ranges were paired before this pass. A deleted reference
                // consumed its range but published no comment.
                ParsedBodyStoryEvent::AnnotationStart(reference) => {
                    let Some(&index) = annotation_indices.get(&reference) else {
                        continue;
                    };
                    crate::BodyStoryEvent::AnnotationStart(index)
                },
                ParsedBodyStoryEvent::AnnotationEnd(reference) => {
                    let Some(&index) = annotation_indices.get(&reference) else {
                        continue;
                    };
                    crate::BodyStoryEvent::AnnotationEnd(index)
                },
                // A revision group without text (`{\revised \par}`) has no
                // revision to point at; `ReviewDefect::RevisionWithoutText`
                // was recorded when the group closed, and its events are
                // dropped.
                ParsedBodyStoryEvent::RevisionStart(id) => {
                    let Some(index) = self.revision_event_indices.get(id).copied().flatten() else {
                        continue;
                    };
                    crate::BodyStoryEvent::RevisionStart(index)
                },
                ParsedBodyStoryEvent::RevisionEnd(id) => {
                    let Some(index) = self.revision_event_indices.get(id).copied().flatten() else {
                        continue;
                    };
                    crate::BodyStoryEvent::RevisionEnd(index)
                },
                ParsedBodyStoryEvent::DeletedBreak { owner, offset } => {
                    if let Some(index) = self.revision_event_indices.get(owner).copied().flatten() {
                        let breaks = &mut self.text_provenance.deleted_breaks;
                        crate::error::try_reserve_one(breaks, "deleted break positions")?;
                        breaks.push((output.len(), index, offset));
                    }
                    continue;
                },
                ParsedBodyStoryEvent::RevisionDeletion(id) => {
                    let Some(index) = self.revision_event_indices.get(id).copied().flatten() else {
                        continue;
                    };
                    crate::BodyStoryEvent::RevisionDeletion(index)
                },
            };
            output.push(resolved);
        }
        Ok(output)
    }
}
