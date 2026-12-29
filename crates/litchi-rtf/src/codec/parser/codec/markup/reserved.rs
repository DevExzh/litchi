//! Bookmark names outside the main story share Word's document-wide namespace.

use super::{ControlWord, Parser, Token};

impl Parser<'_> {
    /// Reuse the bookmark reader with the enclosing code page and Unicode
    /// fallback width. Do not interpret the enclosing story or its fields.
    pub(crate) fn reserved_names(mut self, body: &[(u32, u32)]) -> crate::Result<Vec<String>> {
        let mut known = body.iter().peekable();
        let mut scopes = Vec::new();
        let mut encoding = self.current_state()?.encoding;
        let mut skip = self.current_state()?.unicode_skip;
        while let Some(token) = self.tokens.get(self.pos) {
            match token {
                Token::OpenBrace => scopes.push((encoding, skip)),
                Token::CloseBrace => {
                    if let Some(outer) = scopes.pop() {
                        (encoding, skip) = outer;
                    }
                },
                Token::Control(ControlWord::BookmarkStart) => {
                    let offset = self.token_offset(self.pos);
                    if known.next_if(|m| m.0 as usize == offset).is_none() && self.pos > 0 {
                        let state = self.current_state_mut()?;
                        state.encoding = encoding;
                        state.unicode_skip = skip;
                        self.pos -= 1;
                        self.parse_bookmark_destination()?;
                        if let Some(outer) = scopes.pop() {
                            (encoding, skip) = outer;
                        }
                        continue;
                    }
                },
                Token::Control(ControlWord::UnicodeSkip(n)) => skip = *n,
                Token::Control(control) => encoding = encoding.with_control(control)?,
                _ => {},
            }
            self.pos += 1;
        }
        Ok(self.open_bookmarks.into_keys().collect())
    }
}
