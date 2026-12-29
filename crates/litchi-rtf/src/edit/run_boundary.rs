//! Where an insertion after a run belongs relative to existing ranges.

use crate::lexer::{ControlWord as C, Token};
use crate::parser::control_symbol_text;
use crate::{BodyStoryEvent, Package};
use std::iter::Peekable;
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

/// A separately revised paragraph mark owns its revision controls. Append
/// before the group, so rejecting that revision cannot remove the new run.
pub(super) fn revised_mark(tokens: &[Token<'_>], mark: usize) -> usize {
    let mut i = mark;
    while let Some(previous) = i.checked_sub(1) {
        match tokens.get(previous) {
            Some(Token::Control(
                C::Revised(true) | C::RevisionAuthor(_) | C::RevisionDate(_) | C::InsertRsid(_),
            )) => i = previous,
            Some(Token::Control(c)) if c.is_character_formatting() => i = previous,
            Some(Token::Text(t)) if t.is_empty() => i = previous,
            Some(Token::OpenBrace) => return previous,
            _ => break,
        }
    }
    mark
}

/// Look only in the gap after the final text run. A field or picture
/// can be wrapped in formatting groups or an optional destination.
pub(super) fn has_trailing_content(tokens: &[Token<'_>], mut i: usize) -> bool {
    while let Some(token) = tokens.get(i) {
        match token {
            Token::Control(C::Par | C::TableRowDefaults | C::InTable | C::SectionBreak) => break,
            Token::OpenBrace if super::ordinary_run_group_is_destination(tokens, i) => {
                let mut head = next(tokens, i + 1);
                if matches!(
                    tokens.get(head),
                    Some(Token::Control(C::IgnorableDestination))
                ) {
                    head = next(tokens, head + 1);
                }
                if tokens.get(head).is_some_and(|first| {
                    matches!(classify(first), Step::Stop)
                        || matches!(first, Token::Control(C::Annotation))
                }) {
                    return true;
                }
                let Some(end) = close(tokens, head) else {
                    break;
                };
                i = end;
            },
            _ if matches!(classify(token), Step::Stop) => return true,
            _ => {},
        }
        i += 1;
    }
    false
}

pub(super) struct RangeEnd {
    position: usize,
    bookmark: bool,
    empty: bool,
}

/// Closing destinations in source order. Use the reader's resolved pairs
/// so escaped names, column flags and differently spelled IDs agree.
pub(super) fn ends(source: &Package) -> impl Iterator<Item = RangeEnd> + '_ {
    let model = source.model();
    model
        .body_story_events()
        .iter()
        .filter_map(|event| match *event {
            BodyStoryEvent::BookmarkEnd(i) => {
                let mark = model.bookmarks().bookmarks().get(i)?;
                Some(RangeEnd {
                    position: mark.position + mark.content.len(),
                    bookmark: true,
                    empty: mark.content.is_empty(),
                })
            },
            BodyStoryEvent::AnnotationEnd(i) => {
                let a = source.annotations().get(i)?;
                a.has_reference.then_some(RangeEnd {
                    position: a.range_end,
                    bookmark: false,
                    empty: a.position == a.range_end,
                })
            },
            _ => None,
        })
}

/// Walk the gap once, on the same token stream that identified the run.
/// Only a range end advances the insertion past intervening controls.
pub(super) fn after(
    tokens: &[Token<'_>],
    spans: &[Range<usize>],
    mut i: usize,
    end: usize,
    position: usize,
    ends: &mut Peekable<impl Iterator<Item = RangeEnd>>,
) -> Option<usize> {
    let mut at = end;
    let mut opened = 0usize;
    let mut crossing = false;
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
                    Token::Control(C::BookmarkStart | C::AnnotationRangeStart)
                ) {
                    i = close(tokens, head)?;
                    opened += 1;
                    closing = None;
                } else if let Token::Control(kind @ (C::BookmarkEnd | C::AnnotationRangeEnd)) =
                    first
                {
                    i = close(tokens, head)?;
                    while ends.next_if(|m| m.position < position).is_some() {}
                    let marker = ends.next_if(|m| {
                        m.position == position && m.bookmark == matches!(kind, C::BookmarkEnd)
                    });
                    // A range ending here that did not contain the run must
                    // have opened in this gap. Pass it only as a whole.
                    if opened > 0 && marker?.empty {
                        opened -= 1;
                    } else {
                        crossing = true;
                    }
                    if crossing && opened == 0 {
                        if undecided {
                            return None;
                        }
                        at = spans.get(i)?.end;
                        closing = Some(wrappers);
                        crossing = false;
                    }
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
    // An old range ended under a new one that extends past the next
    // visible item. Neither side of the crossing is a valid insertion.
    (!crossing).then_some(at)
}
