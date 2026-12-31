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
    // A proofing or bookmark boundary has no text of its own. The native
    // story writer keeps the exact marker, including its position among runs.
    for inline in paragraph.inlines()? {
        match inline {
            Inline::BookmarkStart(_) | Inline::BookmarkEnd(_) => {},
            Inline::Unknown(item) if item.kind() == InlineKind::ProofError => {},
            Inline::Run(run)
                if run
                    .contents()?
                    .iter()
                    .all(|part| matches!(part, RunContent::Image(_) | RunContent::Text(_))) => {},
            _ => return Err(refused.into()),
        }
    }
    let current = paragraph.text()?;
    if current == text {
        return Ok(());
    }
    if current.is_empty() {
        edit.append_run(position, &NewRun::new(text))?;
    } else {
        let path = ElementPath::new([ElementStep::Paragraph(position)]);
        let story = edit.story_within(&[path])?;
        let replacements = pieces(&story, &current, &text, refused.into())?;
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

pub(super) use super::super::word::SHADING_PATTERNS;
