use super::{
    ControlWord, Cow, Destination, IndexEntry, IndexPageReference, MAX_NAVIGATION_ENTRIES,
    MAX_NAVIGATION_ENTRY_DEPTH, MAX_NAVIGATION_ENTRY_TEXT_BYTES,
    MAX_NAVIGATION_ENTRY_TEXT_TOTAL_BYTES, NavigationEntry, ParsedBodyStoryEvent, Parser,
    TableOfContentsEntry, Token, control_symbol_text,
};

impl<'a> Parser<'a> {
    pub(super) fn parse_navigation_entry_destination(&mut self) -> crate::Result<()> {
        if self.navigation_entries.len() >= MAX_NAVIGATION_ENTRIES {
            return Err(crate::Error::MalformedDocument(
                "RTF navigation-entry count limit exceeded".to_string(),
            ));
        }
        let state = self.prepare_revision_event()?;
        let entry = match self.tokens.get(self.pos) {
            Some(Token::Control(ControlWord::IndexEntry)) => self.parse_index_entry()?,
            Some(Token::Control(ControlWord::TableOfContentsEntry)) => {
                self.parse_table_of_contents_entry(false)?
            },
            Some(Token::Control(ControlWord::TableOfContentsEntryNoPage)) => {
                self.parse_table_of_contents_entry(true)?
            },
            _ => {
                return Err(crate::Error::MalformedDocument(
                    "invalid RTF navigation-entry destination".to_string(),
                ));
            },
        };
        entry.validate()?;
        let added = entry.text_bytes().ok_or_else(|| {
            crate::Error::MalformedDocument("RTF navigation-entry size overflow".to_string())
        })?;
        let position = entry.position();
        self.navigation_entry_text_bytes = self
            .navigation_entry_text_bytes
            .checked_add(added)
            .ok_or_else(|| {
                crate::Error::MalformedDocument("RTF navigation-entry size overflow".to_string())
            })?;
        if self.navigation_entry_text_bytes > MAX_NAVIGATION_ENTRY_TEXT_TOTAL_BYTES {
            return Err(crate::Error::MalformedDocument(
                "RTF navigation-entry aggregate text limit exceeded".to_string(),
            ));
        }
        let index = self.navigation_entries.len();
        self.navigation_entries.push(entry);
        if state.in_table || state.table_nesting_level >= 2 {
            self.push_cell_story_event(
                state.table_nesting_level,
                crate::CellStoryEvent::NavigationEntry(crate::CellStoryReference {
                    index,
                    position,
                }),
            )?;
        } else {
            self.body_story_events.push(ParsedBodyStoryEvent::Resolved(
                crate::BodyStoryEvent::NavigationEntry(index),
            ));
        }
        Ok(())
    }

    pub(super) fn parse_generated_list_marker(
        &mut self,
        kind: crate::GeneratedListMarkerKind,
    ) -> crate::Result<()> {
        if self.current_state()?.destination != Destination::DocumentBody {
            return Err(crate::Error::MalformedDocument(
                "RTF generated list marker may occur only in the visible document body".to_string(),
            ));
        }
        if self.generated_list_markers.len()
            >= crate::generated_list_marker::MAX_GENERATED_LIST_MARKERS
        {
            return Err(crate::Error::LimitExceeded {
                resource: "generated list-marker count",
                observed: self.generated_list_markers.len() + 1,
                limit: crate::generated_list_marker::MAX_GENERATED_LIST_MARKERS,
            });
        }

        let marker_start = self.pos.saturating_sub(1);
        self.pos += 1;
        let mut depth = 0usize;
        let mut unicode_skip = self.current_state()?.unicode_skip.max(0);
        let mut text = String::new();
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) if depth == 0 => {
                    self.pos += 1;
                    let marker = crate::GeneratedListMarker {
                        kind,
                        text: Cow::Borrowed(self.arena.alloc_str(&text)),
                        position: self.body_text_len,
                    };
                    marker.validate()?;
                    if self.generated_list_markers.last().is_some_and(|previous| {
                        previous.position == marker.position && previous.kind == marker.kind
                    }) {
                        // Paragraphs inside table cells do not advance the
                        // body position, so their markers coincide.
                        let offset = self.token_offset(marker_start);
                        self.tolerance.record(
                            crate::leniency::DestinationDefect::CoincidentListMarker,
                            offset,
                        );
                        return Ok(());
                    }
                    self.generated_list_marker_text_bytes = self
                        .generated_list_marker_text_bytes
                        .checked_add(marker.text.len())
                        .ok_or_else(|| {
                            crate::Error::MalformedDocument(
                                "RTF generated list-marker text size overflow".to_string(),
                            )
                        })?;
                    if self.generated_list_marker_text_bytes
                        > crate::generated_list_marker::MAX_GENERATED_LIST_MARKER_TOTAL_BYTES
                    {
                        return Err(crate::Error::MalformedDocument(
                            "RTF generated list-marker text exceeds the aggregate safety limit"
                                .to_string(),
                        ));
                    }
                    let index = self.generated_list_markers.len();
                    self.generated_list_markers.push(marker);
                    self.body_story_events.push(ParsedBodyStoryEvent::Resolved(
                        crate::BodyStoryEvent::GeneratedListMarker(index),
                    ));
                    return Ok(());
                },
                Some(Token::CloseBrace) => {
                    depth -= 1;
                    self.pos += 1;
                },
                Some(Token::OpenBrace) => {
                    if matches!(
                        self.tokens.get(self.pos + 1),
                        Some(Token::Control(ControlWord::IgnorableDestination))
                    ) || matches!(
                        self.tokens.get(self.pos + 1),
                        Some(Token::Control(
                            ControlWord::Field
                                | ControlWord::Object
                                | ControlWord::Picture
                                | ControlWord::Shape(_)
                                | ControlWord::ShapeGroup(_)
                                | ControlWord::FormField
                                | ControlWord::DataField
                        ))
                    ) {
                        return Err(crate::Error::MalformedDocument(
                            "RTF generated list marker contains an active nested destination"
                                .to_string(),
                        ));
                    }
                    depth = depth.checked_add(1).ok_or_else(|| {
                        crate::Error::MalformedDocument(
                            "RTF generated list-marker nesting depth overflow".to_string(),
                        )
                    })?;
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::Unicode(code))) => {
                    text.push_str(&self.parse_style_unicode(*code, unicode_skip)?);
                },
                Some(Token::Control(ControlWord::UnicodeSkip(value))) => {
                    unicode_skip = (*value).max(0);
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::Tab)) => {
                    text.push('\t');
                    self.pos += 1;
                },
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    text.push_str(control_symbol_text(control).unwrap_or_default());
                    self.pos += 1;
                },
                Some(Token::Control(
                    ControlWord::Field
                    | ControlWord::Object
                    | ControlWord::Picture
                    | ControlWord::Shape(_)
                    | ControlWord::ShapeGroup(_)
                    | ControlWord::FormField
                    | ControlWord::DataField
                    | ControlWord::Par
                    | ControlWord::Line,
                )) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF generated list marker contains active or structural content"
                            .to_string(),
                    ));
                },
                Some(Token::Control(_)) => self.pos += 1,
                Some(Token::Text(value)) => {
                    text.push_str(&self.decode_transport_text(value)?);
                    self.pos += 1;
                },
                Some(Token::Binary(_)) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF generated list marker cannot contain binary data".to_string(),
                    ));
                },
                None => return Err(crate::Error::UnexpectedEof),
            }
            if text.len() > crate::generated_list_marker::MAX_GENERATED_LIST_MARKER_BYTES {
                return Err(crate::Error::MalformedDocument(
                    "RTF generated list marker exceeds the safety limit".to_string(),
                ));
            }
        }
    }

    pub(super) fn parse_index_entry(&mut self) -> crate::Result<NavigationEntry<'a>> {
        let position = self.current_story_position()?;
        self.pos += 1; // \xe
        let mut text = String::new();
        let mut index_id = None;
        let mut bold_page_number = false;
        let mut italic_page_number = false;
        let mut page_reference = IndexPageReference::CurrentPage;
        let mut yomi = None;
        let mut saw_yomi = false;
        let mut saw_text = false;
        let mut saw_reference = false;

        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    break;
                },
                Some(Token::OpenBrace) => {
                    match (self.tokens.get(self.pos + 1), self.tokens.get(self.pos + 2)) {
                        (Some(Token::Control(ControlWord::IndexReplacementText)), _) => {
                            if !saw_text || saw_reference {
                                return Err(crate::Error::MalformedDocument(
                                "RTF index entry has a misplaced or duplicate txe/rxe destination".to_string(),
                            ));
                            }
                            page_reference = IndexPageReference::ReplacementText(Cow::Owned(
                                self.parse_navigation_subdestination(false)?,
                            ));
                            saw_reference = true;
                        },
                        (Some(Token::Control(ControlWord::IndexBookmarkRange)), _) => {
                            if !saw_text || saw_reference {
                                return Err(crate::Error::MalformedDocument(
                                "RTF index entry has a misplaced or duplicate txe/rxe destination".to_string(),
                            ));
                            }
                            page_reference = IndexPageReference::BookmarkRange(Cow::Owned(
                                self.parse_navigation_subdestination(false)?,
                            ));
                            saw_reference = true;
                        },
                        (
                            Some(Token::Control(ControlWord::IgnorableDestination)),
                            Some(Token::Control(ControlWord::IndexPronunciation)),
                        ) => {
                            if !saw_yomi || yomi.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF pxe pronunciation requires one preceding yxe".to_string(),
                                ));
                            }
                            yomi = Some(Cow::Owned(self.parse_navigation_subdestination(true)?));
                        },
                        (Some(Token::Control(ControlWord::IndexYomi)), _) => {
                            if !saw_text || saw_yomi || yomi.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF index entry has a misplaced or duplicate yxe group"
                                        .to_string(),
                                ));
                            }
                            yomi = Some(Cow::Owned(self.parse_index_yomi_group()?));
                            saw_yomi = true;
                        },
                        _ => {
                            if saw_reference || yomi.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF index entry text must precede its subdestinations"
                                        .to_string(),
                                ));
                            }
                            self.parse_navigation_text_group(&mut text, true, 1)?;
                            saw_text = !text.is_empty();
                        },
                    }
                },
                Some(Token::Control(ControlWord::IndexIdentifier(value))) => {
                    if saw_text || index_id.is_some() {
                        return Err(crate::Error::MalformedDocument(
                            "RTF xef must occur once before index text".to_string(),
                        ));
                    }
                    let identifier = value.ok_or_else(|| {
                        crate::Error::MalformedDocument("RTF xef requires a parameter".to_string())
                    })?;
                    index_id = Some(u8::try_from(identifier).map_err(|_err| {
                        crate::Error::MalformedDocument(
                            "RTF xef parameter is out of range".to_string(),
                        )
                    })?);
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::IndexBold(value))) => {
                    if saw_text || bold_page_number {
                        return Err(crate::Error::MalformedDocument(
                            "RTF bxe must occur once before index text".to_string(),
                        ));
                    }
                    bold_page_number = *value;
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::IndexItalic(value))) => {
                    if saw_text || italic_page_number {
                        return Err(crate::Error::MalformedDocument(
                            "RTF ixe must occur once before index text".to_string(),
                        ));
                    }
                    italic_page_number = *value;
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::IndexYomi)) => {
                    if !saw_text || saw_yomi {
                        return Err(crate::Error::MalformedDocument(
                            "RTF yxe must occur once after index text".to_string(),
                        ));
                    }
                    saw_yomi = true;
                    self.pos += 1;
                },
                Some(_) => {
                    if saw_reference || yomi.is_some() {
                        return Err(crate::Error::MalformedDocument(
                            "RTF index text cannot follow a subdestination".to_string(),
                        ));
                    }
                    self.parse_navigation_text_token(&mut text, true, 1)?;
                    saw_text = !text.is_empty();
                },
                None => return Err(crate::Error::UnexpectedEof),
            }
        }
        if saw_yomi != yomi.is_some() {
            return Err(crate::Error::MalformedDocument(
                "RTF yxe and pxe pronunciation controls must occur together".to_string(),
            ));
        }
        let mut entry = IndexEntry::new(position, Cow::Owned(text))?;
        entry.index_id = index_id;
        entry.bold_page_number = bold_page_number;
        entry.italic_page_number = italic_page_number;
        entry.page_reference = page_reference;
        entry.yomi = yomi;
        entry.validate()?;
        Ok(NavigationEntry::Index(entry))
    }

    pub(super) fn parse_index_yomi_group(&mut self) -> crate::Result<String> {
        self.pos += 2; // group open and \yxe
        let state = self.current_state()?.clone();
        self.states.push(state);
        if !matches!(
            (self.tokens.get(self.pos), self.tokens.get(self.pos + 1)),
            (
                Some(Token::OpenBrace),
                Some(Token::Control(ControlWord::IgnorableDestination))
            )
        ) || !matches!(
            self.tokens.get(self.pos + 2),
            Some(Token::Control(ControlWord::IndexPronunciation))
        ) {
            return Err(crate::Error::MalformedDocument(
                "RTF yxe group must contain one immediate starred pxe destination".to_string(),
            ));
        }
        let value = self.parse_navigation_subdestination(true)?;
        if !matches!(self.tokens.get(self.pos), Some(Token::CloseBrace)) {
            return Err(crate::Error::MalformedDocument(
                "RTF yxe group must contain only its pxe destination".to_string(),
            ));
        }
        self.pos += 1;
        self.states.pop();
        Ok(value)
    }

    pub(super) fn parse_table_of_contents_entry(
        &mut self,
        suppress_page_number: bool,
    ) -> crate::Result<NavigationEntry<'a>> {
        let position = self.current_story_position()?;
        self.pos += 1; // \tc or \tcn
        let mut text = String::new();
        let mut table_id = b'C';
        let mut level = 1u8;
        let mut saw_table = false;
        let mut saw_level = false;
        // `\tcfN` and `\tclN` read inside nested formatting groups, which
        // Word writes as `{\tc {\b Heading \tcl2}}`.
        let outer_nested_controls = self.nested_entry_controls.replace(Vec::new());
        loop {
            let entry_control = match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    break;
                },
                Some(Token::Control(
                    control @ (ControlWord::TableOfContentsTable(_)
                    | ControlWord::TableOfContentsLevel(_)),
                )) => Some((*control, false)),
                Some(Token::OpenBrace) => {
                    self.parse_navigation_text_group(&mut text, true, 1)?;
                    None
                },
                Some(_) => {
                    self.parse_navigation_text_token(&mut text, true, 1)?;
                    None
                },
                None => return Err(crate::Error::UnexpectedEof),
            };
            let nested = std::mem::take(self.nested_entry_controls.get_or_insert_with(Vec::new));
            let controls = nested
                .into_iter()
                .map(|(control, offset)| (control, offset, true))
                .chain(entry_control.map(|(control, _)| {
                    let offset = self.token_offset(self.pos);
                    self.pos += 1;
                    (control, offset, false)
                }));
            for (control, offset, nested) in controls.collect::<Vec<_>>() {
                let (seen, value) = match control {
                    ControlWord::TableOfContentsTable(value) => (&mut saw_table, value),
                    ControlWord::TableOfContentsLevel(value) => (&mut saw_level, value),
                    _ => continue,
                };
                // RTF 1.9.1 places each control once before the entry text.
                let misplaced = nested || *seen || !text.is_empty();
                *seen = true;
                let value = u8::try_from(value).map_err(|_err| {
                    crate::Error::MalformedDocument(
                        "RTF tcf or tcl parameter is out of range".to_string(),
                    )
                })?;
                if matches!(control, ControlWord::TableOfContentsTable(_)) {
                    table_id = value;
                } else {
                    level = value;
                }
                if misplaced {
                    self.tolerance.record(
                        crate::leniency::DestinationDefect::MisplacedEntryControl,
                        offset,
                    );
                }
            }
        }
        self.nested_entry_controls = outer_nested_controls;
        let mut entry = TableOfContentsEntry::new(position, Cow::Owned(text))?;
        entry.table_id = table_id;
        entry.level = level;
        entry.suppress_page_number = suppress_page_number;
        entry.validate()?;
        Ok(NavigationEntry::TableOfContents(entry))
    }

    pub(super) fn parse_navigation_subdestination(
        &mut self,
        starred: bool,
    ) -> crate::Result<String> {
        self.pos += if starred { 3 } else { 2 }; // group, optional star, destination
        let state = self.current_state()?.clone();
        self.states.push(state);
        let mut value = String::new();
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    self.states.pop();
                    break;
                },
                Some(Token::OpenBrace) => {
                    self.parse_navigation_text_group(&mut value, false, 1)?;
                },
                Some(_) => self.parse_navigation_text_token(&mut value, false, 1)?,
                None => return Err(crate::Error::UnexpectedEof),
            }
        }
        if value.is_empty() {
            return Err(crate::Error::MalformedDocument(
                "RTF navigation subdestination text cannot be empty".to_string(),
            ));
        }
        Ok(value)
    }

    pub(super) fn parse_navigation_text_group(
        &mut self,
        output: &mut String,
        visible: bool,
        depth: usize,
    ) -> crate::Result<()> {
        if depth > MAX_NAVIGATION_ENTRY_DEPTH {
            return Err(crate::Error::MalformedDocument(
                "RTF navigation-entry nesting limit exceeded".to_string(),
            ));
        }
        self.pos += 1; // group open
        let state = self.current_state()?.clone();
        self.states.push(state);
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    self.states.pop();
                    return Ok(());
                },
                // Word writes the heading's bookmark inside the entry text:
                // `{\tc {\b {\*\bkmkstart _Toc1}Heading}}`.
                Some(Token::OpenBrace)
                    if visible
                        && matches!(
                            self.tokens.get(self.pos + 1..self.pos + 3),
                            Some([
                                Token::Control(ControlWord::IgnorableDestination),
                                Token::Control(
                                    ControlWord::BookmarkStart | ControlWord::BookmarkEnd
                                ),
                            ])
                        )
                        && self.navigation_bookmarks_allowed() =>
                {
                    self.pos += 1;
                    self.parse_bookmark_destination()?;
                },
                Some(Token::OpenBrace)
                    if matches!(
                        self.tokens.get(self.pos + 1),
                        Some(Token::Control(ControlWord::IgnorableDestination))
                    ) =>
                {
                    let offset = self.token_offset(self.pos);
                    self.pos += 1;
                    self.preserve_unknown_destination()?;
                    self.tolerance.record(
                        crate::leniency::DestinationDefect::UninterpretableDestination,
                        offset,
                    );
                },
                Some(Token::OpenBrace) => {
                    self.parse_navigation_text_group(output, visible, depth + 1)?;
                },
                Some(_) => self.parse_navigation_text_token(output, visible, depth)?,
                None => return Err(crate::Error::UnexpectedEof),
            }
        }
    }

    /// Whether a bookmark inside navigation-entry text can be read as a body
    /// bookmark: the entry belongs to the non-table main body.
    fn navigation_bookmarks_allowed(&self) -> bool {
        self.states
            .iter()
            .rev()
            .find(|state| state.destination != Destination::Other)
            .is_some_and(|state| {
                state.destination == Destination::DocumentBody
                    && !state.in_table
                    && state.table_nesting_level < 2
            })
    }

    pub(super) fn parse_navigation_text_token(
        &mut self,
        output: &mut String,
        visible: bool,
        _depth: usize,
    ) -> crate::Result<()> {
        let decoded = match self.tokens.get(self.pos) {
            Some(Token::Text(text)) => {
                let decoded = self.decode_transport_text(text)?;
                self.pos += 1;
                Some(decoded)
            },
            Some(Token::Control(ControlWord::Unicode(code))) => {
                Some(self.parse_navigation_unicode_sequence(*code)?)
            },
            Some(Token::Control(ControlWord::Par | ControlWord::Line)) => {
                self.pos += 1;
                Some("\n".to_string())
            },
            Some(Token::Control(ControlWord::Tab)) => {
                self.pos += 1;
                Some("\t".to_string())
            },
            Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                let decoded = control_symbol_text(control).unwrap_or_default().to_string();
                self.pos += 1;
                Some(decoded)
            },
            Some(Token::Control(
                control @ (ControlWord::TableOfContentsTable(_)
                | ControlWord::TableOfContentsLevel(_)),
            )) if self.nested_entry_controls.is_some() => {
                let control = *control;
                let offset = self.token_offset(self.pos);
                self.pos += 1;
                if let Some(controls) = self.nested_entry_controls.as_mut() {
                    controls.push((control, offset));
                }
                None
            },
            Some(Token::Control(control)) => {
                if Self::forbidden_navigation_control(control) {
                    return Err(crate::Error::MalformedDocument(
                        "RTF navigation entries cannot contain active or nested destinations"
                            .to_string(),
                    ));
                }
                let control_word = *control;
                self.pos += 1;
                self.apply_control_word(&control_word)?;
                None
            },
            Some(Token::Binary(_)) => {
                return Err(crate::Error::MalformedDocument(
                    "RTF navigation entries cannot contain binary data".to_string(),
                ));
            },
            Some(Token::OpenBrace | Token::CloseBrace) => {
                return Err(crate::Error::MalformedDocument(
                    "invalid RTF navigation-entry group structure".to_string(),
                ));
            },
            None => return Err(crate::Error::UnexpectedEof),
        };
        if let Some(decoded_text) = decoded {
            let new_len = output
                .len()
                .checked_add(decoded_text.len())
                .ok_or_else(|| {
                    crate::Error::MalformedDocument(
                        "RTF navigation-entry size overflow".to_string(),
                    )
                })?;
            if new_len > MAX_NAVIGATION_ENTRY_TEXT_BYTES {
                return Err(crate::Error::MalformedDocument(
                    "RTF navigation-entry text limit exceeded".to_string(),
                ));
            }
            output.push_str(&decoded_text);
            if visible && !self.current_state()?.formatting.hidden {
                self.append_semantic_text(&decoded_text)?;
            }
        }
        Ok(())
    }

    pub(super) fn parse_navigation_unicode_sequence(
        &mut self,
        first_code: i32,
    ) -> crate::Result<String> {
        let skip_count = self.current_state()?.unicode_skip.max(0).cast_unsigned() as usize;
        let mut utf16 = super::unicode::UnicodeRun::default();
        let mut code = first_code;
        let mut remainder = String::new();
        loop {
            utf16.push(code as u16, self.pos);
            self.pos += 1;
            let mut fallback_skip = skip_count;
            while fallback_skip > 0 {
                match self.tokens.get(self.pos) {
                    Some(Token::Text(text)) => {
                        let count = text.chars().count();
                        if count <= fallback_skip {
                            fallback_skip -= count;
                        } else {
                            remainder.extend(text.chars().skip(fallback_skip));
                            fallback_skip = 0;
                        }
                        self.pos += 1;
                    },
                    Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                        fallback_skip -= 1;
                        self.pos += 1;
                    },
                    _ => break,
                }
            }
            if !remainder.is_empty() {
                break;
            }
            match self.tokens.get(self.pos) {
                Some(Token::Control(ControlWord::Unicode(next))) => code = *next,
                _ => break,
            }
        }
        let mut decoded = String::new();
        self.decode_unicode_run(&utf16, &mut decoded);
        decoded.push_str(&self.decode_transport_text(&remainder)?);
        Ok(decoded)
    }

    pub(super) fn forbidden_navigation_control(control: &ControlWord<'_>) -> bool {
        matches!(
            control,
            ControlWord::IgnorableDestination
                | ControlWord::Field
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
                | ControlWord::Header
                | ControlWord::HeaderFirst
                | ControlWord::HeaderLeft
                | ControlWord::HeaderRight
                | ControlWord::Footer
                | ControlWord::FooterFirst
                | ControlWord::FooterLeft
                | ControlWord::FooterRight
                | ControlWord::FontTable
                | ControlWord::ColorTable
                | ControlWord::StyleSheet
                | ControlWord::ListTable
                | ControlWord::ListOverrideTable
                | ControlWord::RevisionTable
                | ControlWord::IndexEntry
                | ControlWord::IndexIdentifier(_)
                | ControlWord::IndexBold(_)
                | ControlWord::IndexItalic(_)
                | ControlWord::IndexReplacementText
                | ControlWord::IndexBookmarkRange
                | ControlWord::IndexYomi
                | ControlWord::IndexPronunciation
                | ControlWord::TableOfContentsEntry
                | ControlWord::TableOfContentsEntryNoPage
                | ControlWord::TableOfContentsTable(_)
                | ControlWord::TableOfContentsLevel(_)
        )
    }
}
