//! Character formatting and runs inside native math.
use super::{ControlWord, Cow, Parser, Token, ceiling};

// Only errors while decoding or appending loose characters are local.
// Explicit runs, nesting, protection and document limits stay strict.
fn loose_limit(error: crate::Error) -> crate::Error {
    match error {
        crate::Error::LimitExceeded { .. } => {
            crate::Error::UnsupportedContent("oversize ungrouped math run")
        },
        _ => error,
    }
}

impl<'a> Parser<'a> {
    /// Native Word groups character formatting around mr and structure
    /// destinations. Decode children in order, scope Unicode fallback,
    /// foreground color and size to the surrounding group, and
    /// reject controls that would change the destination or document state.
    pub(super) fn append_math_content_group(
        &mut self,
        content: &mut Vec<crate::MathObject<'a>>,
        depth: usize,
    ) -> crate::Result<()> {
        ceiling::MATH_NESTING_DEPTH.check(depth)?;
        if let Some(Token::Control(control)) = self.tokens.get(self.pos + 1) {
            if *control == ControlWord::MathRun {
                ceiling::MATH_OBJECT_COUNT.check(content.len() + 1)?;
                if let Some(run) = self.parse_math_run(depth)? {
                    content.push(run);
                }
                return Ok(());
            }
            if let Some(kind) = Self::math_structure_kind(control) {
                ceiling::MATH_OBJECT_COUNT.check(content.len() + 1)?;
                let object = self.parse_math_structure(kind, depth)?;
                if self.current_state()?.revision_type != Some(crate::RevisionType::Deletion) {
                    content.push(object);
                }
                return Ok(());
            }
        }
        self.expect_token(&Token::OpenBrace)?;
        let state = self.current_state()?.clone();
        self.states.push(state);
        let mut text = String::new();
        let mut fallback_skip = 0usize;
        loop {
            // A run ends where its formatting or its group ends.
            if !text.is_empty()
                && match self.tokens.get(self.pos) {
                    Some(Token::CloseBrace | Token::OpenBrace) => true,
                    Some(Token::Control(control)) => Self::math_character_control(control),
                    _ => false,
                }
            {
                self.push_ungrouped_run(content, std::mem::take(&mut text))
                    .map_err(loose_limit)?;
            }
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    self.states.pop();
                    return Ok(());
                },
                Some(Token::OpenBrace) if self.is_math_marker() => self.skip_group()?,
                Some(Token::OpenBrace) => self.append_math_content_group(content, depth + 1)?,
                Some(Token::Control(control)) if Self::math_character_control(control) => {
                    let control = *control;
                    let state = self.current_state_mut()?;
                    match control {
                        ControlWord::Bold(on) => state.formatting.bold = on,
                        ControlWord::Italic(on) => state.formatting.italic = on,
                        ControlWord::Deleted(on) => {
                            state.revision_type = on.then_some(crate::RevisionType::Deletion);
                        },
                        ControlWord::FontNumber(font) => {
                            state.formatting.font_ref = font.try_into().map_err(|_| {
                                crate::Error::UnsupportedContent("invalid math font")
                            })?
                        },
                        ControlWord::UnicodeSkip(skip) => state.unicode_skip = skip,
                        ControlWord::ColorForeground(color) => {
                            if let Ok(index) = u16::try_from(color) {
                                state.formatting.color_ref = index;
                            }
                        },
                        ControlWord::FontSize(size) => {
                            if let Ok(size) = super::super::font_size(size) {
                                state.formatting.font_size = size;
                            }
                        },
                        ControlWord::Plain => {
                            state.formatting = super::super::Formatting::default()
                        },
                        _ => {},
                    }
                    self.pos += 1;
                },
                Some(Token::Text(space)) if text.is_empty() && space.trim().is_empty() => {
                    self.pos += 1;
                },
                None => return Err(crate::Error::UnexpectedEof),
                // Word omits the mr destination for runs without letters,
                // such as a lone zero, comma, brace or dash.
                _ => {
                    let state = self.current_state()?;
                    let font = state.formatting.font_ref;
                    let mut unicode_skip = state.unicode_skip.max(0).cast_unsigned() as usize;
                    let start = text.len();
                    if !self
                        .consume_destination_text_token_bounded(
                            &mut text,
                            &mut unicode_skip,
                            &mut fallback_skip,
                            crate::math::MAX_MATH_RUN_TEXT_BYTES,
                            "RTF math run text",
                            Some(font),
                        )
                        .map_err(loose_limit)?
                        || text
                            .get(start..)
                            .is_none_or(|s| s.chars().any(char::is_alphabetic))
                    {
                        return Err(crate::Error::MalformedDocument(
                            "RTF math formatting group contains non-formatting content".to_string(),
                        ));
                    }
                },
            }
        }
    }

    fn push_ungrouped_run(
        &mut self,
        content: &mut Vec<crate::MathObject<'a>>,
        text: String,
    ) -> crate::Result<()> {
        ceiling::MATH_OBJECT_COUNT.check(content.len() + 1)?;
        let deleted = self.current_state()?.revision_type == Some(crate::RevisionType::Deletion);
        let format = self.current_state()?.formatting;
        let props = if format.bold {
            Some(crate::MathProperties::new(
                crate::MathPropertiesKind::Run,
                vec![crate::MathProperty::new(
                    crate::MathPropertyName::Style,
                    Cow::Borrowed(if format.italic { "bi" } else { "b" }),
                )?],
            )?)
        } else {
            None
        };
        if let Some(run) = self.finish_math_run(text, props, false, deleted)? {
            content.push(run);
        }
        Ok(())
    }

    pub(super) fn math_character_control(control: &ControlWord<'_>) -> bool {
        matches!(
            control,
            ControlWord::LeftToRightCharacter
                | ControlWord::RightToLeftCharacter
                | ControlWord::LowAnsiCharacter(_)
                | ControlWord::HighAnsiCharacter(_)
                | ControlWord::DoubleByteCharacter(_)
                | ControlWord::LanguageNoProof(_)
                | ControlWord::LanguageEastAsianNoProof(_)
                | ControlWord::NoProof(_)
                | ControlWord::CharacterGrid(_)
                | ControlWord::FontComplexScript(_)
                | ControlWord::AssociatedFontNumber(_)
                | ControlWord::AssociatedFontSize(_)
                | ControlWord::AssociatedLanguage(_)
                | ControlWord::AssociatedBold(_)
                | ControlWord::AssociatedItalic(_)
                | ControlWord::FontNumber(_)
                | ControlWord::FontSize(_)
                | ControlWord::Bold(_)
                | ControlWord::Italic(_)
                | ControlWord::Plain
                | ControlWord::ColorForeground(_)
                | ControlWord::Underline(_)
                | ControlWord::UnderlineNone
                | ControlWord::UnderlineDouble
                | ControlWord::UnderlineDotted
                | ControlWord::UnderlineDashed
                | ControlWord::UnderlineDashDot
                | ControlWord::UnderlineDashDotDot
                | ControlWord::UnderlineWords
                | ControlWord::UnderlineThick
                | ControlWord::UnderlineWave
                | ControlWord::UnderlineHairline
                | ControlWord::UnderlineThickDotted
                | ControlWord::UnderlineThickDashed
                | ControlWord::UnderlineThickDashDot
                | ControlWord::UnderlineThickDashDotDot
                | ControlWord::UnderlineThickLongDash
                | ControlWord::UnderlineLongDash
                | ControlWord::UnderlineHeavyWave
                | ControlWord::UnderlineDoubleWave
                | ControlWord::UnderlineColor(_)
                | ControlWord::Revised(_)
                | ControlWord::Deleted(_)
                | ControlWord::RevisionAuthor(_)
                | ControlWord::RevisionDate(_)
                | ControlWord::DeletedRevisionAuthor(_)
                | ControlWord::DeletedRevisionDate(_)
                | ControlWord::Strike(_)
                | ControlWord::DoubleStrike(_)
                | ControlWord::Superscript(_)
                | ControlWord::Subscript(_)
                | ControlWord::NoSuperSub(_)
                | ControlWord::SmallCaps(_)
                | ControlWord::AllCaps(_)
                | ControlWord::Outline(_)
                | ControlWord::Shadow(_)
                | ControlWord::Emboss(_)
                | ControlWord::Imprint(_)
                | ControlWord::EmphasisMark(..)
                | ControlWord::Unknown("webhidden" | "twoinone", _)
                | ControlWord::BaselineUp(_)
                | ControlWord::BaselineDown(_)
                | ControlWord::Hidden(_)
                | ControlWord::CharSpacing(_)
                | ControlWord::CharSpacingTwips(_)
                | ControlWord::CharScale(_)
                | ControlWord::Kerning(_)
                | ControlWord::Highlight(_)
                | ControlWord::CharacterStyle(_)
                | ControlWord::CharacterBorder(_)
                | ControlWord::CharacterShading(_)
                | ControlWord::CharacterForegroundPattern(_)
                | ControlWord::CharacterBackgroundPattern(_)
                | ControlWord::CharacterShadingPattern(..)
                | ControlWord::BorderWidth(_)
                | ControlWord::BorderColor(_)
                | ControlWord::BorderSpace(_)
                | ControlWord::BorderShadow
                | ControlWord::BorderFrame
                | ControlWord::Language(_)
                | ControlWord::LanguageEastAsian(_)
                | ControlWord::InsertRsid(_)
                | ControlWord::CharStyleRsid(_)
                | ControlWord::UnicodeSkip(_)
        ) || Self::character_border_style(control).is_some()
    }

    // A font or insertion mark can precede the deletion in the same group.
    fn deleted_math_fragment(&self) -> bool {
        for token in self.tokens.iter().skip(self.pos + 1) {
            match token {
                Token::Control(ControlWord::Deleted(true)) => return true,
                Token::Control(c) if Self::math_character_control(c) => {},
                _ => break,
            }
        }
        false
    }

    /// Parse a math run group (`\mr`); `self.pos` is at its opening brace.
    ///
    /// Character formatting controls inside the run are passive and skipped;
    /// only the text, the `\mnor` flag, and `\mrPr` properties are retained.
    fn parse_math_run(&mut self, depth: usize) -> crate::Result<Option<crate::MathObject<'a>>> {
        self.pos += 2; // opening brace and run control
        let mut properties = None;
        let mut normal_text = false;
        let mut letters = Vec::new();
        let mut deleted =
            self.current_state()?.revision_type == Some(crate::RevisionType::Deletion);
        let mut removed = false;
        let mut text = String::new();
        let mut font = self.current_state()?.formatting.font_ref;
        let mut unicode_skip = self.current_state()?.unicode_skip.max(0).cast_unsigned() as usize;
        let mut fallback_skip = 0usize;
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    break;
                },
                Some(Token::OpenBrace) if self.is_math_marker() => self.skip_group()?,
                Some(Token::OpenBrace) if self.deleted_math_fragment() => {
                    self.skip_group()?;
                    removed = true;
                },
                Some(Token::OpenBrace) => {
                    if properties.is_some()
                        || !matches!(
                            self.tokens.get(self.pos + 1),
                            Some(Token::Control(ControlWord::MathRunProperties))
                        )
                    {
                        return Err(crate::Error::MalformedDocument(
                            "RTF math run contains an unsupported group".to_string(),
                        ));
                    }
                    properties = Some(
                        self.parse_math_properties_group(crate::MathPropertiesKind::Run, depth)?,
                    );
                },
                Some(Token::Control(ControlWord::FontNumber(index))) => {
                    font = (*index)
                        .try_into()
                        .map_err(|_| crate::Error::UnsupportedContent("invalid math font"))?;
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::Deleted(on))) => {
                    if *on && !text.is_empty() {
                        // Word keeps the preceding letters and suppresses the
                        // rest of this run until its group closes.
                        self.skip_until_close_brace()?;
                        break;
                    }
                    deleted = *on;
                    self.pos += 1;
                },
                Some(Token::Control(
                    control @ (ControlWord::MathPropertyLiteral(_)
                    | ControlWord::MathPropertyAlign(_)
                    | ControlWord::MathPropertyBreak(_)),
                )) => {
                    if let Some((name, value)) = Self::math_property_name(control) {
                        ceiling::MATH_PROPERTY_COUNT.check(letters.len() + 1)?;
                        let value = value.map_or(Cow::Borrowed("1"), |v| Cow::Owned(v.to_string()));
                        letters.push(crate::MathProperty::new(name, value)?);
                    }
                    self.pos += 1;
                },
                Some(Token::Control(
                    control @ (ControlWord::MathPropertyScript(_)
                    | ControlWord::MathPropertyStyle(_)),
                )) => {
                    use crate::MathPropertyName::{Script, Style};
                    // Word writes numeric selectors directly in mr. Omit
                    // the ordinary defaults exactly as in its DOCX runs.
                    let pair = match control {
                        ControlWord::MathPropertyScript(Some(-1 | 0))
                        | ControlWord::MathPropertyStyle(Some(-1 | 2)) => None,
                        ControlWord::MathPropertyScript(Some(n @ 1..=5)) => {
                            static SCRIPT: [&str; 5] = [
                                "script",
                                "fraktur",
                                "double-struck",
                                "sans-serif",
                                "monospace",
                            ];
                            SCRIPT.get((*n - 1) as usize).map(|value| (Script, *value))
                        },
                        ControlWord::MathPropertyStyle(Some(0)) => Some((Style, "p")),
                        ControlWord::MathPropertyStyle(Some(1)) => Some((Style, "b")),
                        ControlWord::MathPropertyStyle(Some(3)) => Some((Style, "bi")),
                        _ => {
                            return Err(crate::Error::UnsupportedContent(
                                "unknown math letter style",
                            ));
                        },
                    };
                    if let Some((name, value)) = pair {
                        ceiling::MATH_PROPERTY_COUNT.check(letters.len() + 1)?;
                        letters.push(crate::MathProperty::new(name, Cow::Borrowed(value))?);
                    }
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::MathPropertyNormalText(_))) => {
                    normal_text = true;
                    self.pos += 1;
                },
                Some(Token::Binary(_)) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF math run contains binary data".to_string(),
                    ));
                },
                None => return Err(crate::Error::UnexpectedEof),
                _ => {
                    if !self.consume_destination_text_token_bounded(
                        &mut text,
                        &mut unicode_skip,
                        &mut fallback_skip,
                        crate::math::MAX_MATH_RUN_TEXT_BYTES,
                        "RTF math run text",
                        Some(font),
                    )? {
                        if !matches!(self.tokens.get(self.pos), Some(Token::Control(control))
                            if Self::math_character_control(control))
                        {
                            return Err(crate::Error::UnsupportedContent(
                                "unsupported math run control",
                            ));
                        }
                        self.pos += 1;
                    }
                    ceiling::MATH_RUN_TEXT.check(text.len())?;
                },
            }
        }
        if !letters.is_empty() {
            if let Some(props) = &mut properties {
                props.properties.extend(letters);
            } else {
                properties = Some(crate::MathProperties::new(
                    crate::MathPropertiesKind::Run,
                    letters,
                )?);
            }
        }
        let deleted = deleted || (removed && text.is_empty());
        self.finish_math_run(text, properties, normal_text, deleted)
    }

    fn finish_math_run(
        &mut self,
        text: String,
        properties: Option<crate::MathProperties<'a>>,
        normal_text: bool,
        deleted: bool,
    ) -> crate::Result<Option<crate::MathObject<'a>>> {
        self.math_text_bytes = self.math_text_bytes.saturating_add(text.len());
        ceiling::AGGREGATE_MATH_TEXT_BYTES.check(self.math_text_bytes)?;
        let format = self.current_state()?.formatting;
        if let Some(equation) = self.text_provenance.equations.last_mut() {
            if deleted {
                equation.has_deletion = true;
                return Ok(None);
            } else {
                let size = format.font_size.get();
                // An explicit size on every run makes the converter treat
                // the first size as the equation's base.
                equation.runs.push((
                    format.color_ref,
                    if size == equation.base_size { 0 } else { size },
                ));
            }
        }
        Ok(Some(crate::MathObject::Run(crate::MathRun {
            properties,
            normal_text,
            text: Cow::Owned(text),
        })))
    }
}
