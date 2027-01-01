//! Paragraph text replacement when the native direct-text owner has no slot.

use litchi_core::Position;
use litchi_docx::document::substitute::Replacement;
use litchi_docx::document::{Edit, ElementPath, ElementStep, Error, NewRun, Refusal};
use litchi_docx::{Inline, InlineKind, RunContent};

use crate::Result;

pub(super) fn replace_text<P: Clone>(
    edit: &mut Edit<P>,
    position: Position,
    text: String,
) -> Result<()> {
    let refused = match edit.replace_paragraph_text(position, text.as_str()) {
        Ok(_) => return Ok(()),
        Err(
            error @ Error::Refused {
                reason: Refusal::ComplexContent | Refusal::ComplexRun,
                ..
            },
        ) => error,
        Err(error) => return Err(error.into()),
    };
    let snapshot = edit.projected()?;
    let Some(paragraph) = snapshot.paragraph(position) else {
        return Err(refused.into());
    };
    let path = ElementPath::new([ElementStep::Paragraph(position)]);
    let mut equation = false;
    // A proofing or bookmark boundary has no text of its own. The native
    // story writer keeps the exact marker, including its position among runs.
    for inline in paragraph.inlines()? {
        match inline {
            Inline::BookmarkStart(_) | Inline::BookmarkEnd(_) => {},
            Inline::Unknown(item) if item.kind() == InlineKind::ProofError => {},
            Inline::Unknown(item)
                if matches!(item.kind(), InlineKind::Math | InlineKind::MathParagraph) =>
            {
                equation = true;
            },
            Inline::Run(run)
                if run
                    .contents()?
                    .iter()
                    .all(|part| matches!(part, RunContent::Image(_) | RunContent::Text(_))) => {},
            other => {
                let message = match other {
                    Inline::Unknown(item) if item.kind() == InlineKind::ContentControl => {
                        "edit the content control or the runs around it separately"
                    },
                    Inline::Unknown(item) if item.kind() == InlineKind::SimpleField => {
                        "edit the field or the runs around it separately"
                    },
                    Inline::Run(_)
                        if edit
                            .story_within(std::slice::from_ref(&path))?
                            .paragraphs()
                            .iter()
                            .any(|p| !p.fields().is_empty()) =>
                    {
                        "edit the field or the runs around it separately"
                    },
                    _ => return Err(refused.into()),
                };
                if paragraph.text()? == text {
                    return Ok(());
                }
                return Err(crate::Error::new(crate::Code::UnsupportedProperty, message));
            },
        }
    }
    let current = paragraph.text()?;
    if current == text {
        return Ok(());
    }
    if current.is_empty() {
        edit.append_run(position, &NewRun::new(text))?;
    } else {
        let story = edit.story_within(&[path])?;
        let refused = if equation {
            crate::Error::new(
                crate::Code::UnsupportedProperty,
                "edit the runs around the equation separately",
            )
        } else {
            refused.into()
        };
        let mut replacements = pieces(&story, &current, &text, refused)?;
        if equation {
            keep_unchanged_edges(&mut replacements, &current, &text);
        }
        edit.substitute(&story, &replacements)?;
    }
    Ok(())
}

pub(super) fn pieces(
    story: &litchi_docx::document::substitute::Story,
    current: &str,
    text: &str,
    refused: crate::Error,
) -> Result<Vec<Replacement>> {
    let [owner] = story.paragraphs() else {
        return Err(refused);
    };
    if owner.text() != current || !owner.fields().is_empty() {
        return Err(refused);
    }
    let mut remaining = text;
    let mut pieces = owner
        .segments()
        .filter(|part| !part.range().is_empty())
        .peekable();
    let mut replacements = Vec::new();
    while let Some(piece) = pieces.next() {
        let range = piece.range();
        let count = current[range.clone()].chars().count();
        let end = if pieces.peek().is_some() {
            remaining
                .char_indices()
                .nth(count)
                .map_or(remaining.len(), |(byte, _)| byte)
        } else {
            remaining.len()
        };
        replacements.push(Replacement::new(0, range, &remaining[..end]));
        remaining = &remaining[end..];
    }
    if replacements.is_empty() {
        return Err(refused);
    }
    Ok(replacements)
}

/// Share the new text so that what it has in common with the old text at
/// either end stays on its side of an equation. Only the changed middle is
/// divided by position, over the pieces it touches.
fn keep_unchanged_edges(pieces: &mut [Replacement], old: &str, new: &str) {
    let common = |pairs: &mut dyn Iterator<Item = (char, char)>| -> usize {
        pairs
            .take_while(|(a, b)| a == b)
            .map(|(a, _)| a.len_utf8())
            .sum()
    };
    let head = common(&mut old.chars().zip(new.chars()));
    let tail = common(&mut old[head..].chars().rev().zip(new[head..].chars().rev()));
    let changed = head..old.len() - tail;
    let mut middle = &new[head..new.len() - tail];
    let touches = |range: &std::ops::Range<usize>| {
        range.start < changed.end && changed.start < range.end
            || changed.is_empty() && range.start <= head && head <= range.end
    };
    let mut left = pieces.iter().filter(|p| touches(&p.range())).count();
    if changed.is_empty() {
        // An insertion between two pieces belongs to the first of them.
        left = left.min(1);
    }
    for piece in pieces {
        let range = piece.range();
        let mut text = old[range.start..range.end.min(head).max(range.start)].to_owned();
        if left > 0 && touches(&range) {
            left -= 1;
            let count = old[range.start.max(changed.start)..range.end.min(changed.end)]
                .chars()
                .count();
            let end = if left == 0 {
                middle.len()
            } else {
                middle
                    .char_indices()
                    .nth(count)
                    .map_or(middle.len(), |(byte, _)| byte)
            };
            text.push_str(&middle[..end]);
            middle = &middle[end..];
        }
        text.push_str(&old[range.start.max(changed.end).min(range.end)..range.end]);
        *piece = Replacement::new(0, range, text);
    }
}

pub(super) use super::super::word::SHADING_PATTERNS;
