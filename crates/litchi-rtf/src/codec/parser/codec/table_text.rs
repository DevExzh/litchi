//! Text destinations in RTF resource tables.

use super::{ControlWord, DeferredText, Parser, Token, ceiling, control_symbol_text};

impl<'a> Parser<'a> {
    pub(super) fn parse_font_name_destination(
        &mut self,
        expected: ControlWord<'a>,
    ) -> crate::Result<DeferredText> {
        if !matches!(self.tokens.get(self.pos), Some(Token::OpenBrace))
            || !matches!(
                self.tokens.get(self.pos + 1),
                Some(Token::Control(ControlWord::IgnorableDestination))
            )
            || self.tokens.get(self.pos + 2) != Some(&Token::Control(expected))
        {
            return Err(crate::Error::MalformedDocument(
                "invalid RTF font-name destination".to_string(),
            ));
        }
        self.pos += 3;
        let mut value = DeferredText::default();
        let mut unicode_skip = self.current_state()?.unicode_skip.max(0);
        while self.pos < self.tokens.len() {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    ceiling::TRANSPORT_TEXT.check(value.source_len())?;
                    return Ok(value);
                },
                Some(Token::Text(text)) => value.push_transport(text)?,
                Some(Token::Control(ControlWord::Unicode(first))) => {
                    self.append_deferred_unicode(&mut value, *first, unicode_skip)?;
                    continue;
                },
                Some(Token::Control(ControlWord::UnicodeSkip(count))) => {
                    unicode_skip = (*count).max(0);
                },
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    value.push_unicode(control_symbol_text(control).unwrap_or_default());
                },
                Some(Token::OpenBrace | Token::Control(_) | Token::Binary(_)) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF font-name destination contains non-text content".to_string(),
                    ));
                },
                None => return Err(crate::Error::UnexpectedEof),
            }
            self.pos += 1;
            ceiling::TRANSPORT_TEXT.check(value.source_len())?;
        }
        Err(crate::Error::UnexpectedEof)
    }

    pub(super) fn parse_list_text_group(
        &mut self,
        is_name: bool,
        strip_length: bool,
    ) -> crate::Result<String> {
        self.pos += if matches!(
            self.tokens.get(self.pos + 1),
            Some(Token::Control(ControlWord::IgnorableDestination))
        ) {
            3
        } else {
            2
        };
        let mut value = String::new();
        let positions = !is_name && !strip_length;
        let mut unicode_skip = self.current_state()?.unicode_skip.max(0);
        while self.pos < self.tokens.len() {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    let trimmed = value.trim_end_matches(['\r', '\n', ' ']);
                    let stripped = trimmed.strip_suffix(';').unwrap_or(trimmed);
                    if is_name {
                        return Ok(stripped.trim().to_string());
                    }
                    if strip_length {
                        let mut chars = stripped.chars();
                        if chars
                            .next()
                            .is_some_and(|ch| u32::from(ch) <= u8::MAX.into())
                        {
                            return Ok(chars.collect());
                        }
                    }
                    return Ok(stripped.to_string());
                },
                Some(Token::OpenBrace) => {
                    self.skip_group()?;
                    continue;
                },
                // Length and placeholder positions are bytes, even when
                // the surrounding text uses a different code page.
                Some(Token::Text(text)) if positions => value.push_str(text),
                Some(Token::Text(text)) => {
                    let mut chars = text.chars();
                    if strip_length
                        && value.is_empty()
                        && let Some(length) = chars.next()
                    {
                        value.push(length);
                    }
                    value.push_str(&self.decode_transport_text(chars.as_str())?);
                },
                Some(Token::Control(ControlWord::Unicode(first))) => {
                    let decoded = self.parse_style_unicode(*first, unicode_skip)?;
                    value.push_str(&decoded);
                    ceiling::LIST_TEXT.check(value.len())?;
                    continue;
                },
                Some(Token::Control(ControlWord::UnicodeSkip(skip))) => {
                    unicode_skip = (*skip).max(0);
                },
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    value.push_str(control_symbol_text(control).unwrap_or_default());
                },
                Some(_) => {},
                None => break,
            }
            self.pos += 1;
            ceiling::LIST_TEXT.check(value.len())?;
        }
        Err(crate::Error::UnexpectedEof)
    }

    pub(super) fn parse_revision_author_group(&mut self) -> crate::Result<String> {
        self.pos += 1; // opening brace
        let mut author = String::new();
        let mut unicode_skip = self.current_state()?.unicode_skip.max(0);
        while self.pos < self.tokens.len() {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    return Ok(author
                        .trim_end_matches(['\r', '\n', ' '])
                        .strip_suffix(';')
                        .unwrap_or(author.trim_end_matches(['\r', '\n', ' ']))
                        .trim()
                        .to_string());
                },
                Some(Token::OpenBrace) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF revision author contains a nested destination".to_string(),
                    ));
                },
                Some(Token::Text(text)) => author.push_str(&self.decode_transport_text(text)?),
                Some(Token::Control(ControlWord::Unicode(first))) => {
                    let decoded = self.parse_style_unicode(*first, unicode_skip)?;
                    author.push_str(&decoded);
                    continue;
                },
                Some(Token::Control(ControlWord::UnicodeSkip(value))) => {
                    unicode_skip = (*value).max(0);
                },
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    author.push_str(control_symbol_text(control).unwrap_or_default());
                },
                Some(Token::Control(_) | Token::Binary(_)) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF revision author contains a non-text control or binary data"
                            .to_string(),
                    ));
                },
                None => break,
            }
            self.pos += 1;
            ceiling::REVISION_AUTHOR.check(author.len())?;
        }
        Err(crate::Error::UnexpectedEof)
    }
}
