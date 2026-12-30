//! Decode text and binary value destinations inside field instructions.

use super::{ControlWord, Parser, Token, ceiling, control_symbol_text};

impl Parser<'_> {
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
