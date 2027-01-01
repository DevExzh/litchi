//! Decode text and binary value destinations inside field instructions.

use super::{ControlWord, FormFieldBuilder, Parser, Token, ceiling, control_symbol_text};

impl Parser<'_> {
    pub(super) fn parse_form_field_destination(&mut self) -> crate::Result<FormFieldBuilder> {
        self.expect_token(&Token::OpenBrace)?;
        if !matches!(
            self.tokens.get(self.pos),
            Some(Token::Control(ControlWord::IgnorableDestination))
        ) {
            return Err(crate::Error::MalformedDocument(
                "RTF formfield destination must be starred".to_string(),
            ));
        }
        self.pos += 1;
        if !matches!(
            self.tokens.get(self.pos),
            Some(Token::Control(ControlWord::FormField))
        ) {
            return Err(crate::Error::MalformedDocument(
                "invalid RTF formfield destination".to_string(),
            ));
        }
        self.pos += 1;
        let mut builder = FormFieldBuilder::default();
        let mut depth = 1usize;
        while self.pos < self.tokens.len() {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    depth -= 1;
                    if depth == 0 {
                        return Ok(builder);
                    }
                },
                Some(Token::OpenBrace) => {
                    let starred = matches!(
                        self.tokens.get(self.pos + 1),
                        Some(Token::Control(ControlWord::IgnorableDestination))
                    );
                    let control =
                        match (self.tokens.get(self.pos + 1), self.tokens.get(self.pos + 2)) {
                            (
                                Some(Token::Control(ControlWord::IgnorableDestination)),
                                Some(Token::Control(control)),
                            )
                            | (Some(Token::Control(control)), _) => Some(control),
                            _ => None,
                        };
                    if !starred
                        && matches!(
                            control,
                            Some(
                                ControlWord::FormFieldName
                                    | ControlWord::FormFieldFormat
                                    | ControlWord::FormFieldDefaultText
                                    | ControlWord::FormFieldHelpText
                                    | ControlWord::FormFieldStatusText
                                    | ControlWord::FormFieldEntryMacro
                                    | ControlWord::FormFieldExitMacro
                                    | ControlWord::FormFieldListEntry
                            )
                        )
                    {
                        return Err(crate::Error::MalformedDocument(
                            "RTF formfield text destinations must be starred".to_string(),
                        ));
                    }
                    let target = match control {
                        Some(ControlWord::FormFieldName) => &mut builder.name,
                        Some(ControlWord::FormFieldFormat) => &mut builder.format,
                        Some(ControlWord::FormFieldDefaultText) => &mut builder.default_text,
                        Some(ControlWord::FormFieldHelpText) => &mut builder.help_text,
                        Some(ControlWord::FormFieldStatusText) => &mut builder.status_text,
                        Some(ControlWord::FormFieldEntryMacro) => &mut builder.entry_macro,
                        Some(ControlWord::FormFieldExitMacro) => &mut builder.exit_macro,
                        Some(ControlWord::FormFieldListEntry) => {
                            ceiling::FORM_FIELD_LIST_ENTRIES
                                .check(builder.list_entries.len().saturating_add(1))?;
                            builder
                                .list_entries
                                .push(self.parse_form_field_text_destination()?);
                            continue;
                        },
                        Some(
                            ControlWord::FormFieldType(_)
                            | ControlWord::FormFieldTextType(_)
                            | ControlWord::FormFieldMaxLength(_)
                            | ControlWord::FormFieldProtected(_)
                            | ControlWord::FormFieldRecalculate(_)
                            | ControlWord::FormFieldAutomaticSize(_)
                            | ControlWord::FormFieldDefaultResult(_)
                            | ControlWord::FormFieldResult(_)
                            | ControlWord::FormFieldHalfPointSize(_)
                            | ControlWord::FormFieldOwnHelp(_)
                            | ControlWord::FormFieldOwnStatus(_)
                            | ControlWord::FormFieldHasListBox(_),
                        ) => {
                            self.pos += 1;
                            depth = depth
                                .checked_add(1)
                                .ok_or_else(|| ceiling::GROUP_NESTING_DEPTH.exceeded(usize::MAX))?;
                            continue;
                        },
                        // Word repeats text outside the document's code page.
                        // Read the Unicode copy and skip the plain one.
                        Some(ControlWord::UnicodeAlternate) => {
                            self.pos += 2;
                            self.skip_group()?;
                            if !matches!(
                                self.tokens.get(self.pos..self.pos.saturating_add(3)),
                                Some([
                                    Token::OpenBrace,
                                    Token::Control(ControlWord::IgnorableDestination),
                                    Token::Control(ControlWord::UnicodeAlternateDestination),
                                ])
                            ) {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF formfield text lacks its Unicode copy".to_string(),
                                ));
                            }
                            self.pos += 3;
                            depth = depth
                                .checked_add(2)
                                .ok_or_else(|| ceiling::GROUP_NESTING_DEPTH.exceeded(usize::MAX))?;
                            continue;
                        },
                        Some(_) => {
                            return Err(crate::Error::MalformedDocument(
                                "RTF formfield contains an active or unknown nested destination"
                                    .to_string(),
                            ));
                        },
                        None => {
                            self.pos += 1;
                            depth = depth
                                .checked_add(1)
                                .ok_or_else(|| ceiling::GROUP_NESTING_DEPTH.exceeded(usize::MAX))?;
                            continue;
                        },
                    };
                    if target.is_some() {
                        return Err(crate::Error::MalformedDocument(
                            "RTF formfield contains a duplicate text destination".to_string(),
                        ));
                    }
                    *target = Some(self.parse_form_field_text_destination()?);
                },
                Some(Token::Control(control)) => {
                    macro_rules! set_once {
                        ($slot:expr, $value:expr, $name:literal) => {{
                            if $slot.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    concat!("duplicate RTF formfield ", $name).to_string(),
                                ));
                            }
                            $slot = Some($value);
                        }};
                    }
                    match control {
                        ControlWord::FormFieldType(value) => set_once!(
                            builder.field_type,
                            super::super::super::super::form_field::FormFieldType::from_rtf(
                                *value
                            )?,
                            "fftype"
                        ),
                        ControlWord::FormFieldTextType(value) => set_once!(
                            builder.text_type,
                            super::super::super::super::form_field::FormTextType::from_rtf(*value)?,
                            "fftypetxt"
                        ),
                        ControlWord::FormFieldMaxLength(value) => set_once!(
                            builder.max_length,
                            u16::try_from(*value).map_err(|_err| {
                                crate::Error::MalformedDocument(
                                    "RTF ffmaxlen is outside 0..=65535".to_string(),
                                )
                            })?,
                            "ffmaxlen"
                        ),
                        ControlWord::FormFieldProtected(value) => {
                            set_once!(builder.protected, *value, "ffprot");
                        },
                        ControlWord::FormFieldRecalculate(value) => {
                            set_once!(builder.calculate_on_exit, *value, "ffrecalc");
                        },
                        ControlWord::FormFieldAutomaticSize(value) => {
                            set_once!(builder.size_automatically, *value, "ffsize");
                        },
                        ControlWord::FormFieldDefaultResult(value) => {
                            set_once!(builder.default_result, *value, "ffdefres");
                        },
                        ControlWord::FormFieldResult(value) => {
                            set_once!(builder.result, *value, "ffres");
                        },
                        ControlWord::FormFieldHalfPointSize(value) => {
                            set_once!(builder.half_point_size, *value, "ffhps");
                        },
                        ControlWord::FormFieldOwnHelp(value) => {
                            set_once!(builder.own_help, *value, "ffownhelp");
                        },
                        ControlWord::FormFieldOwnStatus(value) => {
                            set_once!(builder.own_status, *value, "ffownstat");
                        },
                        ControlWord::FormFieldHasListBox(value) => {
                            set_once!(builder.has_list_box, *value, "ffhaslistbox");
                        },
                        _ => {
                            return Err(crate::Error::MalformedDocument(
                                "RTF formfield contains an unsupported control".to_string(),
                            ));
                        },
                    }
                    self.pos += 1;
                },
                Some(Token::Text(text)) => {
                    if !self.decode_transport_text(text)?.trim().is_empty() {
                        return Err(crate::Error::MalformedDocument(
                            "RTF formfield contains orphan text".to_string(),
                        ));
                    }
                    self.pos += 1;
                },
                Some(Token::Binary(_)) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF formfield cannot contain binary data".to_string(),
                    ));
                },
                None => return Err(crate::Error::UnexpectedEof),
            }
        }
        Err(crate::Error::UnexpectedEof)
    }

    pub(super) fn parse_form_field_text_destination(&mut self) -> crate::Result<String> {
        self.expect_token(&Token::OpenBrace)?;
        if matches!(
            self.tokens.get(self.pos),
            Some(Token::Control(ControlWord::IgnorableDestination))
        ) {
            self.pos += 1;
        }
        self.pos += 1; // destination control, classified by caller
        let mut text = String::new();
        let mut unicode_skip = self.current_state()?.unicode_skip.max(0);
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    return Ok(text.trim_end_matches(['\r', '\n']).to_string());
                },
                Some(Token::Text(value)) => {
                    text.push_str(&self.decode_transport_text(value)?);
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::Unicode(first))) => {
                    text.push_str(&self.parse_style_unicode(*first, unicode_skip)?);
                },
                Some(Token::Control(ControlWord::UnicodeSkip(value))) => {
                    unicode_skip = (*value).max(0);
                    self.pos += 1;
                },
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    text.push_str(control_symbol_text(control).unwrap_or_default());
                    self.pos += 1;
                },
                Some(Token::OpenBrace | Token::Binary(_) | Token::Control(_)) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF form-field text contains active, nested, or binary data".to_string(),
                    ));
                },
                None => return Err(crate::Error::UnexpectedEof),
            }
            ceiling::FORM_FIELD_STRING.check(text.len())?;
        }
    }

    pub(super) fn parse_data_field_destination(&mut self) -> crate::Result<Vec<u8>> {
        self.expect_token(&Token::OpenBrace)?;
        if matches!(
            self.tokens.get(self.pos),
            Some(Token::Control(ControlWord::IgnorableDestination))
        ) {
            self.pos += 1;
        }
        if !matches!(
            self.tokens.get(self.pos),
            Some(Token::Control(ControlWord::DataField))
        ) {
            return Err(crate::Error::MalformedDocument(
                "invalid RTF datafield destination".to_string(),
            ));
        }
        self.pos += 1;
        let mut high = None;
        let mut data = Vec::new();
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    if high.is_some() {
                        return Err(crate::Error::MalformedDocument(
                            "RTF datafield has an odd hexadecimal digit count".to_string(),
                        ));
                    }
                    return Ok(data);
                },
                Some(Token::Text(text)) => {
                    for byte in text.as_bytes() {
                        if byte.is_ascii_whitespace() {
                            continue;
                        }
                        let nibble = match byte {
                            b'0'..=b'9' => byte - b'0',
                            b'a'..=b'f' => byte - b'a' + 10,
                            b'A'..=b'F' => byte - b'A' + 10,
                            _ => {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF datafield contains a non-hexadecimal character"
                                        .to_string(),
                                ));
                            },
                        };
                        if let Some(first) = high.take() {
                            data.push(first << 4 | nibble);
                        } else {
                            high = Some(nibble);
                        }
                    }
                    self.pos += 1;
                },
                // `#SDATA` is hexadecimal or `\binN` data; Word writes form
                // field data as a `\bin` payload.
                Some(Token::Binary(bytes)) if high.is_none() => {
                    data.extend_from_slice(bytes);
                    self.pos += 1;
                },
                Some(Token::OpenBrace | Token::Binary(_) | Token::Control(_)) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF datafield cannot contain controls, nesting, or binary data"
                            .to_string(),
                    ));
                },
                None => return Err(crate::Error::UnexpectedEof),
            }
            ceiling::DATAFIELD.check(data.len())?;
        }
    }
}
