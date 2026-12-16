//! Bookmark names are character data within a destination that can also
//! carry column bounds, visibility and Unicode skip controls.

use std::ops::Range;

use super::{ControlWord, Error, Group, Source, Splice, Token, escape_with_skip};
use crate::parser::control_symbol_text;

/// Keep all controls surrounding the name, even when a producer switches
/// Unicode fallback count in the middle of it. A complete Unicode escape
/// and its fallback must belong to the same replacement.
pub(super) fn rename(
    source: &Source<'_>,
    group: &Group,
    name: &str,
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    let mut runs: Vec<Range<usize>> = Vec::new();
    let first = group
        .next_word_index(&source.tokens, source.bytes(), &source.spans)
        .saturating_add(1);
    for (token, span) in source
        .tokens
        .iter()
        .zip(&source.spans)
        .take(group.close)
        .skip(first)
    {
        let text = match token {
            Token::Text(_) | Token::Control(ControlWord::Unicode(_)) => true,
            Token::Control(word) => control_symbol_text(word).is_some(),
            _ => false,
        };
        if text {
            if let Some(run) = runs.last_mut().filter(|run| run.end == span.start) {
                run.end = span.end;
            } else {
                runs.push(span.clone());
            }
        }
    }
    let start = runs
        .first()
        .ok_or(Error::unsupported_source("missing RTF bookmark name"))?
        .start;
    let skip = if name.is_ascii() {
        1
    } else {
        source.unicode_skip_at(start)?
    };
    let mut bytes = escape_with_skip(name, skip);
    if source
        .bytes()
        .get(start.wrapping_sub(1))
        .is_some_and(u8::is_ascii_alphanumeric)
    {
        bytes.insert(0, ' ');
    }
    for range in runs {
        out.push(Splice {
            range,
            bytes: std::mem::take(&mut bytes),
        });
    }
    Ok(())
}
