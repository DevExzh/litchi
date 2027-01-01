use super::ceiling;
use super::{
    ControlWord, Cow, Destination, DrawingStoryCapture, Parser, State, Token, control_symbol_text,
    require_parameterless,
};

impl<'a> Parser<'a> {
    /// Return whether the current group contains a modern password-hash
    /// control.  Specialized destinations often consume their child groups
    /// themselves instead of calling [`Self::parse_group`], so the common
    /// group boundary is the one place where a known protected destination
    /// must be rejected before it can be retained as opaque syntax.
    fn current_group_contains_password_hash(&self) -> bool {
        let mut depth = 1usize;
        for token in self.tokens.get(self.pos..).into_iter().flatten() {
            match token {
                Token::OpenBrace => depth = depth.saturating_add(1),
                Token::CloseBrace => {
                    depth = depth.saturating_sub(1);
                    if depth == 0 {
                        break;
                    }
                },
                Token::Control(ControlWord::PasswordHash) => return true,
                Token::Control(_) | Token::Text(_) | Token::Binary(_) => {},
            }
        }
        false
    }

    /// Reject a recognized password-hash destination nested in another
    /// destination.  A modern hash is legal only as a direct root-header
    /// group; accepting it through an opaque or specialized child parser
    /// would turn malformed data into an apparently valid document.
    pub(super) fn reject_nested_password_hash(&self) -> crate::Result<()> {
        let is_direct_password_hash = matches!(
            self.tokens.get(self.pos..self.pos + 2),
            Some([
                Token::Control(ControlWord::IgnorableDestination),
                Token::Control(ControlWord::PasswordHash),
            ])
        );
        // More than the base entry: any open group, the root group included.
        if self.states.len() > 1
            && !is_direct_password_hash
            && self.current_group_contains_password_hash()
        {
            return Err(crate::Error::MalformedDocument(
                "RTF passwordhash destination must occur in the root header".to_string(),
            ));
        }
        Ok(())
    }

    /// Retain the starred group the parser stands just inside of (past its
    /// opening brace) as an inert opaque destination.
    fn retain_uninterpretable_destination(&mut self) -> crate::Result<()> {
        let state = self.current_state()?.clone();
        self.states.push(state);
        self.retain_open_uninterpretable_destination()
    }

    /// Retain the starred group whose state is already pushed, standing just
    /// past its opening brace, as an inert opaque destination, and pop its
    /// state.
    pub(super) fn retain_open_uninterpretable_destination(&mut self) -> crate::Result<()> {
        let group_start = self.pos.saturating_sub(1);
        self.preserve_unknown_destination()?;
        self.states.pop();
        let offset = self.token_offset(group_start);
        self.tolerance.record(
            crate::leniency::DestinationDefect::UninterpretableDestination,
            offset,
        );
        Ok(())
    }

    /// Interpret a retainable starred destination (see
    /// [`super::is_retainable_destination`]) that opens at token `group`.
    ///
    /// When the destination's content cannot be interpreted (a
    /// `MalformedDocument` error), the failure is marked as retainable so
    /// the document reader can retry with the group kept as inert syntax.
    /// Resource limits and every other error type stay hard errors.
    pub(super) fn interpret_retainable_destination<T>(
        &mut self,
        group: usize,
        parse: impl FnOnce(&mut Self) -> crate::Result<T>,
    ) -> crate::Result<T> {
        let result = parse(self);
        if matches!(result, Err(crate::Error::MalformedDocument(_)))
            && super::is_retainable_destination(self.tokens, group)
        {
            self.retainable_failure = Some((group, self.pos));
        }
        result
    }

    /// Whether the paragraph a `{\*\pn ...}` group just opened belongs to
    /// is a table paragraph or outside the body.
    pub(super) fn legacy_paragraph_numbering_owner_is_table(&self) -> bool {
        self.states
            .len()
            .checked_sub(2)
            .and_then(|parent| self.states.get(parent))
            .is_some_and(|owner| {
                owner.destination != Destination::DocumentBody
                    || owner.in_table
                    || owner.table_nesting_level >= 2
            })
    }

    /// Parse a group (content between braces).
    pub(super) fn parse_group(&mut self) -> crate::Result<()> {
        self.expect_token(&Token::OpenBrace)?;
        let group_start = self.pos.saturating_sub(1);
        if self
            .uninterpretable_groups
            .binary_search(&group_start)
            .is_ok()
        {
            return self.retain_uninterpretable_destination();
        }

        // Perform this before destination dispatch.  Field, object, picture,
        // note, header/footer, and unknown-destination parsers all have
        // specialized child loops that otherwise could swallow a known hash.
        self.reject_nested_password_hash()?;

        // Group parsing recurses, so refuse pathological nesting before it can
        // exhaust the call stack. Reporting a typed error keeps a hostile file
        // recoverable instead of aborting the process.
        // The initial state precedes the root, so the current stack length
        // already includes the group about to be entered.
        ceiling::GROUP_NESTING_DEPTH.check(self.states.len())?;

        if self.at_root_group() {
            self.end_root_section_format_run();
        }
        let starts_visible_section_format = self
            .states
            .last()
            .is_some_and(|state| state.destination == Destination::DocumentBody)
            && matches!(
                self.tokens.get(self.pos),
                Some(Token::Control(ControlWord::SectionDefault))
            );

        // Push new state (inherit from parent)
        if let Some(current) = self.states.last() {
            self.states.push(current.clone());
        } else {
            self.states.push(State::default());
        }
        if starts_visible_section_format {
            self.current_state_mut()?.visible_section_format = true;
        }

        let nested_destination = match (self.tokens.get(self.pos), self.tokens.get(self.pos + 1)) {
            (Some(Token::Control(ControlWord::NestedTableProperties(param))), _) => {
                Some((true, *param, 1))
            },
            (Some(Token::Control(ControlWord::NoNestedTables(param))), _) => {
                Some((false, *param, 1))
            },
            (
                Some(Token::Control(ControlWord::IgnorableDestination)),
                Some(Token::Control(ControlWord::NestedTableProperties(param))),
            ) => Some((true, *param, 2)),
            (
                Some(Token::Control(ControlWord::IgnorableDestination)),
                Some(Token::Control(ControlWord::NoNestedTables(param))),
            ) => Some((false, *param, 2)),
            _ => None,
        };
        if let Some((properties, param, consumed)) = nested_destination {
            require_parameterless(
                param,
                if properties {
                    "nesttableprops"
                } else {
                    "nonesttables"
                },
            )?;
            self.pos += consumed;
            if properties {
                self.current_state_mut()?.destination = Destination::NestedTableProperties;
                self.parse_content()?;
            } else {
                self.current_state_mut()?.destination = Destination::Other;
                self.skip_until_close_brace()?;
            }
            self.states.pop();
            return Ok(());
        }

        let review_marker = matches!(
            self.tokens.get(self.pos..self.pos + 2),
            Some([
                Token::Control(ControlWord::IgnorableDestination),
                Token::Control(
                    ControlWord::MathZoneInline
                        | ControlWord::MathZoneDisplay
                        | ControlWord::Annotation
                        | ControlWord::AnnotationInitials
                        | ControlWord::AnnotationAuthor
                        | ControlWord::AnnotationRangeStart
                        | ControlWord::AnnotationRangeEnd
                        | ControlWord::MoveFromStart
                        | ControlWord::MoveFromEnd
                        | ControlWord::MoveToStart
                        | ControlWord::MoveToEnd
                )
            ])
        );
        // Word starts an independent story for a floating shape even when
        // its anchor is inside a deletion. The shape has its own change flags.
        if self.current_state()?.revision_type == Some(crate::RevisionType::Deletion) {
            match self.tokens.get(self.pos) {
                Some(Token::Control(ControlWord::Shape(_) | ControlWord::ShapeGroup(_))) => {
                    self.current_state_mut()?.revision_type = None;
                },
                Some(Token::Control(ControlWord::IgnorableDestination))
                    if matches!(
                        self.tokens.get(self.pos + 1),
                        Some(Token::Control(ControlWord::LegacyDrawingObject))
                    ) =>
                {
                    self.current_state_mut()?.revision_type = None;
                },
                Some(Token::Control(ControlWord::Field)) => {
                    self.parse_field()?;
                    self.skip_until_close_brace()?;
                    self.states.pop();
                    return Ok(());
                },
                Some(Token::Control(ControlWord::Picture | ControlWord::Object))
                    if self.current_state()?.revision_overlap =>
                {
                    // Neither review decision restores this insertion. Keep its
                    // payload inert and byte-exact in the original document.
                    self.preserve_unknown_destination_in(crate::opaque::Context::Review)?;
                    self.states.pop();
                    return Ok(());
                },
                Some(Token::Control(ControlWord::Footnote | ControlWord::Endnote)) => {
                    // The deleted reference has no position in the current story.
                    self.text_provenance.removed_note = true;
                    self.preserve_unknown_destination_in(crate::opaque::Context::Review)?;
                    self.hidden_note_changes(group_start);
                    self.states.pop();
                    return Ok(());
                },
                _ => {},
            }
        }
        if matches!(
            self.tokens.get(self.pos),
            Some(Token::Control(ControlWord::Object))
        ) && let Some(kind) = self.current_state()?.revision_type
        {
            // The revision owns the complete group. Its cached picture and
            // payload do not themselves inherit the surrounding text change.
            if kind == crate::RevisionType::Deletion {
                self.mark_unknown_syntax()?;
                self.skip_until_close_brace()?;
                self.states.pop();
            } else {
                let state = self.current_state_mut()?;
                state.revision_type = None;
                state.change = None;
                self.dispatch_group_destination()?;
            }
            self.track_object(group_start, kind);
            return Ok(());
        }
        if self.current_state()?.revision_type.is_some()
            && !review_marker
            && matches!(
                self.tokens.get(self.pos),
                Some(Token::Control(
                    ControlWord::IgnorableDestination
                        | ControlWord::UserProperties
                        | ControlWord::IndexEntry
                        | ControlWord::TableOfContentsEntry
                        | ControlWord::TableOfContentsEntryNoPage
                        | ControlWord::FontTable
                        | ControlWord::ColorTable
                        | ControlWord::StyleSheet
                        | ControlWord::ListTable
                        | ControlWord::ListOverrideTable
                        | ControlWord::RevisionTable
                        | ControlWord::Info
                        | ControlWord::Shape(_)
                        | ControlWord::ShapeGroup(_)
                        | ControlWord::Picture
                        | ControlWord::Object
                        | ControlWord::Result
                        | ControlWord::Field
                        | ControlWord::Header
                        | ControlWord::HeaderFirst
                        | ControlWord::HeaderLeft
                        | ControlWord::HeaderRight
                        | ControlWord::Footer
                        | ControlWord::FooterFirst
                        | ControlWord::FooterLeft
                        | ControlWord::FooterRight
                        | ControlWord::Footnote
                        | ControlWord::Endnote
                ))
            )
        {
            if matches!(
                self.tokens.get(self.pos),
                Some(Token::Control(
                    ControlWord::Field
                        | ControlWord::Picture
                        | ControlWord::Footnote
                        | ControlWord::Endnote
                        | ControlWord::Shape(_)
                        | ControlWord::ShapeGroup(_)
                        | ControlWord::Object
                ))
            ) {
                return Err(crate::Error::UnsupportedContent(
                    "field, note or drawing in tracked revision text",
                ));
            }
            return Err(crate::Error::MalformedDocument(
                "RTF revision text cannot contain active or external destinations".to_string(),
            ));
        }

        // Check if this is a special group (header, destination, etc.)
        if self.dispatch_group_destination()? {
            return Ok(());
        }

        // Parse group content. A scoped revision marker without any inert text
        // is an orphan rather than an empty tracked change.
        let revision_text_bytes_before = self.revision_text_bytes;
        self.parse_content()?;
        if self.current_state()?.revision_type.is_some()
            && self.revision_text_bytes == revision_text_bytes_before
            && self
                .text_provenance
                .tracking
                .as_ref()
                .is_none_or(|t| t.last_object < group_start)
        {
            // Word marks a revised paragraph mark or page break alone
            // (`{\revised \par}`); the read model holds revisions of text.
            let offset = self.token_offset(group_start);
            self.tolerance
                .record(crate::leniency::ReviewDefect::RevisionWithoutText, offset);
        }
        if self.current_state()?.revision_type
            == Some(super::super::super::annotation::RevisionType::Insertion)
            && self.current_state()?.revision_event_id
                != self
                    .states
                    .get(self.states.len().saturating_sub(2))
                    .and_then(|state| state.revision_event_id)
            && let Some(id) = self.current_state()?.revision_event_id
        {
            self.record_revision_end(id)?;
        }

        Self::validate_drop_cap_state(self.current_state()?, "paragraph group")?;

        // A cell mark can close its own group or share a group with
        // the next cell. Carry the actual state after the pop.
        self.states.pop();
        if self.cell_edits
            && self.text_provenance.grid.as_deref().is_some_and(|g| {
                g.ends_before(
                    self.pos,
                    self.states.len(),
                    self.current_cell_text.is_empty(),
                )
            })
        {
            self.cell_boundary(super::provenance::Edge::Close);
        }

        Ok(())
    }

    /// Word may put a root table inside the Unicode arm of a single \upr.
    /// The two alternatives share one parser state.
    pub(super) fn in_root_table(&self) -> bool {
        self.in_root_child_group() || (self.unicode_alternate_depth == 1 && self.states.len() == 4)
    }

    pub(super) fn parse_unicode_alternate_group(&mut self) -> crate::Result<()> {
        self.pos += 1; // upr
        if !matches!(self.tokens.get(self.pos), Some(Token::OpenBrace)) {
            return Err(crate::Error::MalformedDocument(
                "RTF upr lacks its ANSI fallback group".to_string(),
            ));
        }
        // A Unicode-aware reader must ignore the first (ANSI) representation.
        // It is not retained by the model, so conservatively mark the whole
        // owner as unknown: active syntax inside the skipped branch cannot be
        // proven absent without replaying that branch.
        self.mark_unknown_syntax()?;
        self.skip_group()?;
        // Word can wrap the line between the two representations.
        while matches!(self.tokens.get(self.pos), Some(Token::Text(s)) if s.trim().is_empty()) {
            self.pos += 1;
        }
        if !matches!(
            self.tokens.get(self.pos..self.pos + 3),
            Some([
                Token::OpenBrace,
                Token::Control(ControlWord::IgnorableDestination),
                Token::Control(ControlWord::UnicodeAlternateDestination),
            ])
        ) {
            return Err(crate::Error::MalformedDocument(
                "RTF upr lacks its starred ud destination".to_string(),
            ));
        }
        self.pos += 3;
        self.unicode_alternate_depth = self
            .unicode_alternate_depth
            .checked_add(1)
            .ok_or_else(|| ceiling::UPR_NESTING.exceeded(usize::MAX))?;
        ceiling::UPR_NESTING.check(self.unicode_alternate_depth)?;
        let parsed = self.parse_content();
        self.unicode_alternate_depth -= 1;
        parsed?;
        self.expect_token(&Token::CloseBrace)?; // outer upr group
        Ok(())
    }

    pub(super) fn parse_note_separator_destination(
        &mut self,
        kind: crate::NoteSeparatorKind,
    ) -> crate::Result<crate::NoteSeparator<'a>> {
        if !self.in_root_child_group() || self.has_flushed_body_text() {
            return Err(crate::Error::MalformedDocument(
                "RTF note separators must occur at document scope before body text".to_string(),
            ));
        }
        self.pos += 2; // ignorable marker and destination
        self.current_note_separator_active = true;
        self.current_note_separator_elements.clear();
        self.current_note_separator_drawings = DrawingStoryCapture::default();
        let mut unicode_skip = self.current_state()?.unicode_skip.max(0);
        self.parse_note_separator_elements(&mut unicode_skip, 0)?;
        self.current_note_separator_active = false;
        let drawings = std::mem::take(&mut self.current_note_separator_drawings);
        let separator = crate::NoteSeparator {
            kind,
            elements: std::mem::take(&mut self.current_note_separator_elements),
            shapes: drawings.shapes,
            shape_groups: drawings.shape_groups,
        };
        separator.validate()?;
        Ok(separator)
    }

    pub(super) fn parse_note_separator_elements(
        &mut self,
        unicode_skip: &mut i32,
        depth: usize,
    ) -> crate::Result<()> {
        ceiling::NOTE_SEPARATOR_NESTING.check(depth)?;
        while self.pos < self.tokens.len() {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    return Ok(());
                },
                Some(Token::OpenBrace) => {
                    if self.is_root_drawing_group() {
                        self.parse_group()?;
                        continue;
                    }
                    let direct = self.tokens.get(self.pos + 1);
                    let starred = self.tokens.get(self.pos + 2);
                    if matches!(
                        direct,
                        Some(Token::Control(
                            ControlWord::Field
                                | ControlWord::Object
                                | ControlWord::Picture
                                | ControlWord::Shape(_)
                                | ControlWord::ShapeGroup(_)
                                | ControlWord::Footnote
                                | ControlWord::Endnote
                        ))
                    ) || (matches!(
                        direct,
                        Some(Token::Control(ControlWord::IgnorableDestination))
                    ) && matches!(
                        starred,
                        Some(Token::Control(
                            ControlWord::Field
                                | ControlWord::Object
                                | ControlWord::Picture
                                | ControlWord::Shape(_)
                                | ControlWord::ShapeGroup(_)
                        ))
                    )) {
                        return Err(crate::Error::MalformedDocument(
                            "RTF note separator cannot contain fields, objects, pictures, or active destinations".to_string(),
                        ));
                    }
                    self.pos += 1;
                    self.parse_note_separator_elements(unicode_skip, depth + 1)?;
                    continue;
                },
                Some(Token::Text(text)) => {
                    let decoded = self.decode_transport_text(text)?;
                    self.push_note_separator_text(decoded);
                },
                Some(Token::Control(ControlWord::Unicode(first))) => {
                    let decoded = self.parse_style_unicode(*first, *unicode_skip)?;
                    self.push_note_separator_text(decoded);
                    continue;
                },
                Some(Token::Control(ControlWord::UnicodeSkip(value))) => {
                    *unicode_skip = (*value).max(0);
                },
                Some(Token::Control(ControlWord::NoteSeparatorCharacter)) => self
                    .current_note_separator_elements
                    .push(crate::NoteSeparatorElement::SeparatorMark),
                Some(Token::Control(ControlWord::NoteContinuationSeparatorCharacter)) => self
                    .current_note_separator_elements
                    .push(crate::NoteSeparatorElement::ContinuationSeparatorMark),
                Some(Token::Control(ControlWord::Par)) => {
                    self.current_note_separator_elements
                        .push(crate::NoteSeparatorElement::ParagraphBreak);
                    self.current_note_separator_drawings.story_offset += 1;
                },
                Some(Token::Control(ControlWord::Line)) => {
                    self.current_note_separator_elements
                        .push(crate::NoteSeparatorElement::LineBreak);
                    self.current_note_separator_drawings.story_offset += 1;
                },
                Some(Token::Control(ControlWord::Tab)) => {
                    self.push_note_separator_text("\t".to_string());
                },
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => self
                    .push_note_separator_text(
                        control_symbol_text(control).unwrap_or_default().to_string(),
                    ),
                Some(Token::Binary(_)) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF note separator cannot contain binary data".to_string(),
                    ));
                },
                Some(Token::Control(_)) => {}, // formatting is inert
                None => return Err(crate::Error::UnexpectedEof),
            }
            self.pos += 1;
            ceiling::NOTE_SEPARATOR_ELEMENTS.check(self.current_note_separator_elements.len())?;
            let text_bytes = self
                .current_note_separator_elements
                .iter()
                .map(|element| match element {
                    crate::NoteSeparatorElement::Text(text) => text.len(),
                    crate::NoteSeparatorElement::SeparatorMark
                    | crate::NoteSeparatorElement::ContinuationSeparatorMark
                    | crate::NoteSeparatorElement::ParagraphBreak
                    | crate::NoteSeparatorElement::LineBreak
                    | crate::NoteSeparatorElement::Drawing(_) => 0,
                })
                .sum::<usize>();
            ceiling::NOTE_SEPARATOR_TEXT.check(text_bytes)?;
        }
        Err(crate::Error::UnexpectedEof)
    }

    pub(super) fn push_note_separator_text(&mut self, text: String) {
        if text.is_empty() {
            return;
        }
        self.current_note_separator_drawings.story_offset += text.len();
        if let Some(crate::NoteSeparatorElement::Text(existing)) =
            self.current_note_separator_elements.last_mut()
        {
            existing.to_mut().push_str(&text);
        } else {
            self.current_note_separator_elements
                .push(crate::NoteSeparatorElement::Text(Cow::Owned(text)));
        }
    }
}
