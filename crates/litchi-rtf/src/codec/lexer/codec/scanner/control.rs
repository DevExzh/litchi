use super::super::control_word::{ControlWord, match_control_word};
use super::super::lexer::Lexer;
use super::super::model::Token;

use std::borrow::Cow;

impl<'a> Lexer<'a> {
    /// Get the next token.
    pub(in crate::codec::lexer) fn next_token(&mut self) -> crate::Result<Token<'a>> {
        if self.pos >= self.input.len() {
            return Err(crate::Error::UnexpectedEof);
        }

        let ch = self.current_char()?;
        match ch {
            '{' => {
                self.advance()?;
                // A producer may wrap immediately before the destination.
                // Keep those line breaks in the opening token's byte span.
                while matches!(self.input.as_bytes().get(self.pos), Some(b'\r' | b'\n')) {
                    self.pos += 1;
                }
                Ok(Token::OpenBrace)
            },
            '}' => {
                self.advance()?;
                Ok(Token::CloseBrace)
            },
            '\\' => self.parse_control_word(),
            _ => self.parse_text(),
        }
    }

    /// Parse a control word or control symbol.
    fn parse_control_word(&mut self) -> crate::Result<Token<'a>> {
        self.advance()?; // Skip '\'

        if self.pos >= self.input.len() {
            return Err(crate::Error::UnexpectedEof);
        }

        let ch = self.current_char()?;

        // Handle special control symbols
        match ch {
            '\\' | '{' | '}' => {
                let start = self.pos;
                self.advance()?;
                return Ok(Token::Text(Cow::Borrowed(
                    self.source_range(start, self.pos)?,
                )));
            },
            '\'' => return self.parse_hex_char(),
            '*' => {
                self.advance()?;
                return Ok(Token::Control(ControlWord::IgnorableDestination));
            },
            '\n' | '\r' => {
                self.advance()?;
                return Ok(Token::Control(ControlWord::Par));
            },
            '~' => {
                self.advance()?;
                return Ok(Token::Control(ControlWord::NonBreakingSpace));
            },
            '-' => {
                self.advance()?;
                return Ok(Token::Control(ControlWord::OptionalHyphen));
            },
            '_' => {
                self.advance()?;
                return Ok(Token::Control(ControlWord::NonBreakingHyphen));
            },
            _ => {},
        }

        // Parse control word
        let start = self.pos;

        // A control word consists of ASCII letters. A non-ASCII byte ends the
        // name at the start of its scalar, preserving the next token's span.
        self.pos += self
            .remaining()?
            .as_bytes()
            .iter()
            .take_while(|byte| byte.is_ascii_alphabetic())
            .count();

        if start == self.pos {
            return self.parse_unhandled_control_symbol(start);
        }

        let word = self.source_range(start, self.pos)?;

        // Parse optional numeric parameter
        let (param, overflow) = self.parse_numeric_parameter()?;
        let param = match overflow {
            None => param,
            // An overflowing `\binN` length always exceeds the binary
            // payload limit; it must never be read as a short payload.
            Some(_) if word == "bin" => {
                let digits = self.source_range(start + word.len(), self.pos)?;
                if digits.starts_with('-') {
                    return Err(crate::Error::MalformedDocument(
                        "RTF binary length cannot be negative".to_string(),
                    ));
                }
                // A length beyond the address space is reported as the
                // largest observable byte count.
                let observed = digits
                    .parse::<u64>()
                    .ok()
                    .and_then(|value| usize::try_from(value).ok())
                    .unwrap_or(usize::MAX);
                return Err(crate::Error::Limit {
                    kind: crate::SourceLimitKind::BinaryBytes,
                    observed,
                    maximum: self.binary_destination_limit(),
                });
            },
            // An overflowing `\uN` names no character: U+FFFD.
            Some(_) if word == "u" => {
                self.tolerance.record(
                    crate::leniency::ParameterDefect::OverflowingParameter,
                    start.saturating_sub(1),
                );
                Some(i32::from(0xFFFD_u16))
            },
            Some(defect) => {
                self.tolerance.record(defect, start.saturating_sub(1));
                param
            },
        };

        // Skip optional space delimiter after control word
        if self.input.as_bytes().get(self.pos) == Some(&b' ') {
            self.pos += 1;
        }

        // Match control word to enum variant, applying the Word-compatible
        // interpretation of a malformed parameter shape.
        let mut repair = None;
        let control = match_control_word(word, param, &mut repair)?;
        if let Some(defect) = repair {
            self.tolerance.record(defect, start.saturating_sub(1));
        }

        // Handle binary data immediately after \bin. The input uses a one-byte
        // Latin-1 transport mapping, so each scalar maps back to its source byte.
        if let ControlWord::Binary(size) = control {
            return self.parse_binary_payload(size);
        }

        Ok(Token::Control(control))
    }

    /// Tokenize a control symbol the lexer does not translate itself.
    ///
    /// RTF 1.9.1 defines `\|` (formula character) and `\:` (index
    /// subentry), which the model does not interpret. Any other
    /// non-alphabetic character after a backslash is undefined; RTF 1.9.1
    /// tells readers to ignore control symbols they do not recognize, and
    /// Word and LibreOffice (`RTFTokenizer::dispatchKeyword`) do. Both kinds
    /// become [`ControlWord::Unknown`], which the parser retains as an inert
    /// opaque control exactly like an unknown control word; only the
    /// undefined symbols are recorded as repairs. Control symbols take no
    /// delimiter, so a following space stays text.
    fn parse_unhandled_control_symbol(&mut self, start: usize) -> crate::Result<Token<'a>> {
        self.advance()?;
        let symbol = self.source_range(start, self.pos)?;
        if !matches!(symbol, "|" | ":") {
            self.tolerance.record(
                crate::leniency::SyntaxDefect::UnknownControlSymbol,
                start.saturating_sub(1),
            );
        }
        Ok(Token::Control(ControlWord::Unknown(symbol, None)))
    }

    /// Parse numeric parameter after control word.
    ///
    /// A parameter outside the signed 32-bit range is returned repaired,
    /// with the repair the caller records or refuses: a value that fits 32
    /// unsigned bits keeps its bits
    /// ([`crate::leniency::ParameterDefect::UnsignedParameter`]); any other
    /// becomes zero ([`crate::leniency::ParameterDefect::OverflowingParameter`]).
    fn parse_numeric_parameter(
        &mut self,
    ) -> crate::Result<(Option<i32>, Option<crate::leniency::ParameterDefect>)> {
        let remaining = self.remaining()?;
        let digits = remaining.strip_prefix('-').unwrap_or(remaining);
        let digit_count = digits.bytes().take_while(u8::is_ascii_digit).count();
        let parameter_len = remaining.len() - digits.len() + digit_count;
        if parameter_len == 0 {
            return Ok((None, None));
        }

        let start = self.pos;
        self.pos += parameter_len;
        let num_str = self.source_range(start, self.pos)?;
        let overflowing = match num_str.parse::<i32>() {
            Ok(num) => return Ok((Some(num), None)),
            Err(error) => match error.kind() {
                std::num::IntErrorKind::PosOverflow | std::num::IntErrorKind::NegOverflow => {
                    num_str.parse::<u32>().ok()
                },
                _ => return Err(error.into()),
            },
        };
        Ok(match overflowing {
            Some(unsigned) => (
                Some(unsigned.cast_signed()),
                Some(crate::leniency::ParameterDefect::UnsignedParameter),
            ),
            None => (
                Some(0),
                Some(crate::leniency::ParameterDefect::OverflowingParameter),
            ),
        })
    }
}
