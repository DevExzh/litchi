//! Where an insertion after a run belongs relative to existing ranges.

use crate::lexer::{ControlWord as C, Token};
use crate::parser::control_symbol_text;
use std::ops::Range;

enum Step {
    Pass,
    Stop,
    Undecided,
}

fn classify(token: &Token<'_>) -> Step {
    match token {
        Token::OpenBrace | Token::CloseBrace => Step::Pass,
        Token::Text(text) if text.is_empty() => Step::Pass,
        Token::Text(_) => Step::Stop,
        Token::Control(c) if c.is_character_formatting() => Step::Pass,
        Token::Control(c) if control_symbol_text(c).is_some() => Step::Stop,
        Token::Control(
            C::Unicode(_)
            | C::Tab
            | C::Line
            | C::Page(_)
            | C::Column(_)
            | C::Par
            | C::TableCell
            | C::NestedTableCell(_)
            | C::TableRow
            | C::SectionBreak
            | C::Field
            | C::FormField
            | C::BookmarkStart
            | C::AnnotationRangeStart
            | C::Picture
            | C::ShapePicture(_)
            | C::NonShapePicture(_)
            | C::Object
            | C::Shape(_)
            | C::ShapeGroup(_)
            | C::LegacyDrawingObject
            | C::Footnote
            | C::Endnote
            | C::FootnoteNumber(_)
            | C::AnnotationMark
            | C::CurrentDate
            | C::CurrentDateLong
            | C::CurrentDateAbbreviated
            | C::CurrentTime,
        ) => Step::Stop,
        _ => Step::Undecided,
    }
}

/// A physical line ending is tokenized as empty text.
fn next(tokens: &[Token<'_>], mut i: usize) -> usize {
    while matches!(tokens.get(i), Some(Token::Text(t)) if t.is_empty()) {
        i += 1;
    }
    i
}

/// The closing brace of a destination, including nested payload groups.
fn close(tokens: &[Token<'_>], mut i: usize) -> Option<usize> {
    let mut depth = 1;
    loop {
        match tokens.get(i)? {
            Token::OpenBrace => depth += 1,
            Token::CloseBrace if depth == 1 => return Some(i),
            Token::CloseBrace => depth -= 1,
            _ => {},
        }
        i += 1;
    }
}

/// Walk the gap once, on the same token stream that identified the run.
/// Only a range end advances the insertion past intervening controls.
pub(super) fn after(
    tokens: &[Token<'_>],
    spans: &[Range<usize>],
    mut i: usize,
    end: usize,
) -> Option<usize> {
    let mut at = end;
    let mut undecided = false;
    let mut wrappers = 0usize;
    let mut closing = None;
    while let Some(token) = tokens.get(i) {
        match token {
            Token::OpenBrace => {
                let head = next(tokens, i + 1);
                let optional = matches!(
                    tokens.get(head),
                    Some(Token::Control(C::IgnorableDestination))
                );
                let head = if optional {
                    next(tokens, head + 1)
                } else {
                    head
                };
                let first = tokens.get(head)?;
                if matches!(
                    first,
                    Token::Control(C::BookmarkEnd | C::AnnotationRangeEnd)
                ) {
                    if undecided {
                        return None;
                    }
                    i = close(tokens, head)?;
                    at = spans.get(i)?.end;
                    closing = Some(wrappers);
                } else if optional || super::ordinary_run_group_is_destination(tokens, i) {
                    if matches!(first, Token::Control(_)) && matches!(classify(first), Step::Stop) {
                        break;
                    }
                    // Payload text in an unknown destination is not visible.
                    undecided = true;
                    i = close(tokens, head)?;
                } else {
                    wrappers += 1;
                }
            },
            Token::CloseBrace => {
                let span = spans.get(i)?;
                // Close wrappers opened solely around the end marker. Keep
                // the original placement for runs without adjacent ranges.
                match closing {
                    Some(n) if n > 0 && n == wrappers && !undecided => {
                        at = span.end;
                        closing = Some(n - 1);
                    },
                    None if at == span.start => at = span.end,
                    _ => {},
                }
                wrappers = wrappers.saturating_sub(1);
            },
            _ => match classify(token) {
                Step::Pass => {},
                Step::Stop => break,
                Step::Undecided => undecided = true,
            },
        }
        i += 1;
    }
    Some(at)
}
