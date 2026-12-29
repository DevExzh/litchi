//! Text destinations within the document information group.

use super::super::{
    ControlWord as Word, InfoTextField, Parser, Token, ceiling, group_end,
    resources::info_text_field,
};
use std::borrow::Cow;

// A producer can wrap the source line between the two groups.
fn next_member(tokens: &[Token<'_>], mut at: usize) -> usize {
    while matches!(tokens.get(at), Some(Token::Text(s)) if s.trim().is_empty()) {
        at += 1;
    }
    at
}

fn unstar(tokens: &[Token<'_>], at: usize) -> usize {
    at + usize::from(matches!(
        tokens.get(at),
        Some(Token::Control(Word::IgnorableDestination))
    ))
}

/// Anonymous groups may wrap the property. Never look through an
/// unknown destination for a property name, even in the fallback branch.
fn destination(tokens: &[Token<'_>], mut at: usize) -> Option<usize> {
    loop {
        at = next_member(tokens, at);
        if !matches!(tokens.get(at), Some(Token::OpenBrace)) {
            return Some(unstar(tokens, at));
        }
        let name = unstar(tokens, next_member(tokens, at + 1));
        match tokens.get(name)? {
            Token::OpenBrace => at = name,
            Token::Control(Word::Unknown(..)) => at = group_end(tokens, at),
            _ => return Some(name),
        }
    }
}

impl Parser<'_> {
    /// A plain property can follow a Unicode alternative in documents that
    /// have been edited. Keep the last value but still reject duplicate plain
    /// destinations. A repeated starred destination is optional.
    pub(in super::super) fn info_member(
        &mut self,
        plain: &mut u16,
        remaining: &mut usize,
    ) -> crate::Result<bool> {
        let at = unstar(self.tokens, self.pos);
        let wrapped = matches!(
            self.tokens.get(at),
            Some(Token::Control(Word::UnicodeAlternate))
        );
        let start = if wrapped {
            next_member(self.tokens, at + 1)
        } else {
            at + 1
        };
        let key = if wrapped {
            if !matches!(self.tokens.get(start), Some(Token::OpenBrace)) {
                return Ok(false);
            }
            let Some(key) = destination(self.tokens, start + 1) else {
                return Ok(false);
            };
            key
        } else {
            at
        };
        let Some(field) = self.tokens.get(key).and_then(info_text_field) else {
            return Ok(false);
        };
        let bit = 1 << field as u8;
        if !wrapped && *plain & bit != 0 {
            if at != self.pos {
                self.skip_open_info_group()?;
                return Ok(true);
            }
            return Err(crate::Error::MalformedDocument(
                "RTF info text destination occurs more than once".to_string(),
            ));
        }
        if !wrapped {
            *plain |= bit;
        }
        let skip = self.current_state()?.unicode_skip.max(0) as usize;
        let mut value = String::new();
        let member = self.pos;
        self.pos = start;
        let result = if wrapped {
            self.info_alternate(&mut value, skip, 1, Some((field, key + 1)))
        } else {
            self.info_contents(&mut value, skip, 1)
        };
        let text = value.trim_end_matches(['\r', '\n']);
        match result {
            Ok(()) if text.len() <= *remaining => *remaining -= text.len(),
            // Only local text limits are recoverable. Re-scan the entire
            // member from its opening brace, including both alternatives,
            // so a nested failure cannot leak tokens into the next member.
            Err(crate::Error::LimitExceeded { resource, .. })
                if [
                    ceiling::INFO_TEXT.resource,
                    ceiling::TRANSPORT_TEXT.resource,
                    ceiling::DECODED_TRANSPORT_TEXT.resource,
                ]
                .contains(&resource) =>
            {
                return self.skip_oversized_info(member);
            },
            Ok(()) => return self.skip_oversized_info(member),
            Err(error) => return Err(error),
        }
        let allocated = self.arena.alloc_str(text);
        let text_value = Some(Cow::Borrowed(&*allocated));
        match field {
            InfoTextField::Title => self.info.title = text_value,
            InfoTextField::Subject => self.info.subject = text_value,
            InfoTextField::Author => self.info.author = text_value,
            InfoTextField::Manager => self.info.manager = text_value,
            InfoTextField::Company => self.info.company = text_value,
            InfoTextField::Operator => self.info.operator = text_value,
            InfoTextField::Category => self.info.category = text_value,
            InfoTextField::Keywords => self.info.keywords = text_value,
            InfoTextField::Comment => self.info.comment = text_value,
            InfoTextField::DocumentComment => self.info.document_comment = text_value,
            InfoTextField::HyperlinkBase => self.info.hyperlink_base = text_value,
        }
        Ok(true)
    }

    fn skip_oversized_info(&mut self, member: usize) -> crate::Result<bool> {
        self.pos = member;
        self.skip_open_info_group()?;
        let offset = self.token_offset(member.saturating_sub(1));
        self.tolerance.record(
            crate::leniency::DestinationDefect::OversizedInfoText,
            offset,
        );
        Ok(true)
    }

    /// The ANSI branch identifies the member even if its Unicode copy is
    /// missing or damaged. Word puts the skip count before the inner group.
    fn info_alternate(
        &mut self,
        text: &mut String,
        skip: usize,
        depth: usize,
        field: Option<(InfoTextField, usize)>,
    ) -> crate::Result<()> {
        let ansi = self.pos;
        self.skip_open_info_group()?;
        let end = self.pos;
        let ud = next_member(self.tokens, group_end(self.tokens, ansi));
        let mut at = unstar(self.tokens, ud + 1);
        if matches!(self.tokens.get(ud), Some(Token::OpenBrace))
            && matches!(
                self.tokens.get(at),
                Some(Token::Control(Word::UnicodeAlternateDestination))
            )
        {
            at += 1;
            let mut uc = skip;
            while let Some(Token::Control(Word::UnicodeSkip(n))) = self.tokens.get(at) {
                uc = (*n).max(0) as usize;
                at += 1;
            }
            let start = match field {
                Some((key, _)) => destination(self.tokens, at)
                    .filter(|&name| self.tokens.get(name).and_then(info_text_field) == Some(key))
                    .map(|name| name + 1),
                None => Some(at),
            };
            if let Some(start) = start {
                let old = text.len();
                let repairs = self.tolerance.total();
                self.pos = start;
                self.info_contents(text, uc, depth + 1)?;
                if self.tolerance.total() == repairs {
                    self.pos = end;
                    return Ok(());
                }
                text.truncate(old);
            }
        }
        self.pos = field.map_or(ansi + 1, |(_, start)| start);
        self.info_contents(text, skip, depth + 1)?;
        self.pos = end;
        Ok(())
    }

    /// Each nested formatting group inherits its own copy of the skip count.
    fn info_contents(
        &mut self,
        text: &mut String,
        mut skip: usize,
        depth: usize,
    ) -> crate::Result<()> {
        ceiling::GROUP_NESTING_DEPTH.check(depth)?;
        let mut fallback = 0;
        while let Some(token) = self.tokens.get(self.pos) {
            match token {
                Token::CloseBrace => {
                    self.pos += 1;
                    return Ok(());
                },
                Token::OpenBrace => {
                    fallback = 0;
                    self.pos += 1;
                    let at = unstar(self.tokens, self.pos);
                    if matches!(
                        self.tokens.get(at),
                        Some(Token::Control(Word::UnicodeAlternate))
                    ) && matches!(self.tokens.get(at + 1), Some(Token::OpenBrace))
                    {
                        self.pos = at + 1;
                        self.info_alternate(text, skip, depth + 1, None)?;
                    } else if at != self.pos {
                        self.skip_open_info_group()?;
                    } else {
                        self.info_contents(text, skip, depth + 1)?;
                    }
                },
                Token::Control(_) | Token::Binary(_) if fallback > 0 => {
                    self.pos += 1;
                    fallback -= 1;
                },
                _ => {
                    if !self.consume_destination_text_token(
                        text,
                        &mut skip,
                        &mut fallback,
                        "RTF info text",
                    )? {
                        self.pos += 1;
                    }
                },
            }
            ceiling::INFO_TEXT.check(text.len())?;
        }
        Err(crate::Error::UnexpectedEof)
    }
}
