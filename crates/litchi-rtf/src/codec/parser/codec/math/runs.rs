//! Character formatting and runs inside native math.
use super::{ControlWord, Cow, Parser, Token, ceiling};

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
        if matches!(self.tokens.get(self.pos + 1), Some(Token::Control(control))
            if *control == ControlWord::MathRun || Self::math_structure_kind(control).is_some())
        {
            ceiling::MATH_OBJECT_COUNT.check(content.len() + 1)?;
            content.push(self.parse_math_object(depth)?);
            return Ok(());
        }
        self.expect_token(&Token::OpenBrace)?;
        let state = self.current_state()?.clone();
        self.states.push(state);
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    self.states.pop();
                    return Ok(());
                },
                Some(Token::OpenBrace) => self.append_math_content_group(content, depth + 1)?,
                Some(Token::Control(control)) if Self::math_character_control(control) => {
                    let control = *control;
                    let state = self.current_state_mut()?;
                    match control {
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
                // Word omits the mr destination when the run is a lone zero.
                Some(Token::Text(text)) if text.as_ref() == "0" => {
                    ceiling::MATH_OBJECT_COUNT.check(content.len() + 1)?;
                    content.push(self.finish_math_run("0".into(), None, false)?);
                    self.pos += 1;
                },
                Some(Token::Text(text)) if text.trim().is_empty() => self.pos += 1,
                None => return Err(crate::Error::UnexpectedEof),
                _ => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF math formatting group contains non-formatting content".to_string(),
                    ));
                },
            }
        }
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
                | ControlWord::Strike(_)
                | ControlWord::DoubleStrike(_)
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

    /// Parse a math run group (`\mr`); `self.pos` is at its opening brace.
    ///
    /// Character formatting controls inside the run are passive and skipped;
    /// only the text, the `\mnor` flag, and `\mrPr` properties are retained.
    pub(super) fn parse_math_run(&mut self, depth: usize) -> crate::Result<crate::MathObject<'a>> {
        self.pos += 2; // opening brace and run control
        let mut properties = None;
        let mut normal_text = false;
        let mut text = String::new();
        let mut unicode_skip = self.current_state()?.unicode_skip.max(0).cast_unsigned() as usize;
        let mut fallback_skip = 0usize;
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    break;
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
                    if !self.consume_destination_text_token(
                        &mut text,
                        &mut unicode_skip,
                        &mut fallback_skip,
                        "run",
                    )? {
                        // Passive character formatting is not retained.
                        self.pos += 1;
                    }
                    ceiling::MATH_RUN_TEXT.check(text.len())?;
                },
            }
        }
        self.finish_math_run(text, properties, normal_text)
    }

    fn finish_math_run(
        &mut self,
        text: String,
        properties: Option<crate::MathProperties<'a>>,
        normal_text: bool,
    ) -> crate::Result<crate::MathObject<'a>> {
        self.math_text_bytes = self.math_text_bytes.saturating_add(text.len());
        ceiling::AGGREGATE_MATH_TEXT_BYTES.check(self.math_text_bytes)?;
        let format = self.current_state()?.formatting;
        if let Some(equation) = self.text_provenance.equations.last_mut() {
            equation
                .runs
                .push((format.color_ref, format.font_size.get()));
        }
        Ok(crate::MathObject::Run(crate::MathRun {
            properties,
            normal_text,
            text: Cow::Owned(text),
        }))
    }
}
