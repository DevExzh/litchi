//! Identify label properties which the six direct run settings cannot carry.
//! Track the remaining character state only when a link uses it.

use super::{ControlWord, Parser, State, Token};
use crate::{Formatting, UnderlineStyle};

#[derive(Default)]
pub(super) struct Loss {
    scopes: Vec<Scope>,
    omitted: Vec<usize>,
}

struct Scope {
    depth: usize,
    extra: Formatting,
    controls: Vec<usize>,
}

// Compare all parsed properties after removing exactly what LinkFormat
// represents. New native character properties participate automatically.
fn extra(f: Formatting) -> Formatting {
    let plain = Formatting::default();
    Formatting {
        font_ref: plain.font_ref,
        font_size: plain.font_size,
        color_ref: plain.color_ref,
        bold: false,
        italic: false,
        underline: plain.underline,
        ..f
    }
}

impl Loss {
    pub(super) fn omit(&mut self, token: usize) {
        self.omitted.push(token);
    }

    pub(super) fn start(&mut self, format: Formatting) {
        self.scopes.clear();
        let inherited = extra(format);
        if inherited != Formatting::default() {
            self.scopes.push(Scope {
                depth: 0,
                extra: inherited,
                controls: vec![0],
            });
        }
    }

    pub(super) fn close(&mut self, depth: usize) {
        if self.scopes.last().is_some_and(|s| s.depth == depth) {
            self.scopes.pop();
        }
    }

    pub(super) fn destination(&mut self, parser: &Parser<'_>, open: usize) {
        let first = open + 1;
        let star = matches!(
            parser.tokens.get(first),
            Some(Token::Control(ControlWord::IgnorableDestination))
        );
        self.omitted.push(first + usize::from(star));
    }

    pub(super) fn control(
        &mut self,
        word: &ControlWord<'_>,
        token: usize,
        depth: usize,
    ) -> UnderlineStyle {
        let mut state = State::default();
        if let Some(scope) = self.scopes.last() {
            state.formatting = scope.extra;
        }
        let before = state.formatting;
        if Parser::apply_style_property(&mut state, word).is_err()
            || matches!(word, ControlWord::Unknown(..))
        {
            self.omitted.push(token);
            return UnderlineStyle::None;
        }
        let after = extra(state.formatting);
        if after != before {
            if self.scopes.last().is_none_or(|s| s.depth != depth) {
                self.scopes.push(Scope {
                    depth,
                    extra: after,
                    controls: Vec::new(),
                });
            }
            if let Some(s) = self.scopes.last_mut() {
                s.extra = after;
                if after == Formatting::default() {
                    s.controls.clear();
                } else {
                    s.controls.push(token);
                }
            }
        }
        state.formatting.underline
    }

    pub(super) fn text(&mut self) {
        // Consume the control names once. A group closed before any text
        // or a property reset before the text produces no warning.
        for scope in self.scopes.iter_mut().rev() {
            if scope.extra == Formatting::default() {
                break;
            }
            self.omitted.append(&mut scope.controls);
        }
    }

    pub(super) fn finish(self, parser: &mut Parser<'_>) {
        for token in self.omitted {
            let name = if token == 0 {
                "inherited character properties"
            } else {
                let Some(raw) = parser
                    .token_bytes(&(token..token + 1))
                    .and_then(|span| parser.source?.get(span))
                else {
                    continue;
                };
                let word = raw
                    .trim_start_matches(['\r', '\n'])
                    .strip_prefix('\\')
                    .unwrap_or_default();
                let n = word.bytes().take_while(u8::is_ascii_alphabetic).count();
                if n == 0 {
                    continue;
                }
                word.get(..n).unwrap_or_default()
            };
            let names = &mut parser.text_provenance.link_omissions;
            if !names.contains(name) {
                names.insert(name.into());
            }
        }
    }
}
