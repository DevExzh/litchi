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
        let replacements = pieces(&story, &current, &text, refused)?;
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
    // A leading note mark occupies a story offset but no editable text.
    let visible = current
        .strip_prefix(litchi_docx::document::substitute::OBJECT)
        .unwrap_or(current);
    let mut share = litchi_docx::document::substitute::keep_unchanged_edges(visible, text);
    let mut remaining = text;
    let mut pieces = owner
        .segments()
        .filter(|part| !part.range().is_empty())
        .peekable();
    let mut replacements = Vec::new();
    while let Some(piece) = pieces.next() {
        let range = piece.range();
        let count = share(current[range.clone()].chars().count());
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
