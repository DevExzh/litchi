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
        let [owner] = story.paragraphs() else {
            return Err(refused.into());
        };
        if owner.text() != current || !owner.fields().is_empty() {
            return Err(refused.into());
        }
        let mut remaining = text.as_str();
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
            return Err(refused.into());
        }
        edit.substitute(&story, &replacements)?;
    }
    Ok(())
}

pub(super) fn set_wrapped<P: Clone>(
    edit: &mut Edit<P>,
    paragraph: &ElementPath,
    position: Position,
    setter: super::setters::Setter,
    value: Option<crate::value::Scalar<'_>>,
) -> Result<()> {
    let story = edit.story_within(std::slice::from_ref(paragraph))?;
    let range = story.wrapped_run_text(0, position)?.ok_or_else(|| {
        super::element::refusal("the wrapped run has no contiguous editable text")
    })?;
    if setter.is_text() {
        let text = super::write::text_value(value)?;
        edit.substitute(&story, &[Replacement::new(0, range, text)])?;
    } else {
        let mut failure = None;
        edit.substitute_formatted(&story, &[Replacement::keep(0, range).formatted()], |run| {
            if let Err(error) = setter.apply_run(run, value) {
                failure = Some(error);
            }
        })?;
        if let Some(error) = failure {
            return Err(error);
        }
    }
    Ok(())
}

/// Binary Word shading codes that have an exact ST_Shd spelling.
pub(super) const SHADING_PATTERNS: &[(i64, &str)] = &[
    (0, "clear"),
    (1, "solid"),
    (2, "pct5"),
    (3, "pct10"),
    (4, "pct20"),
    (5, "pct25"),
    (6, "pct30"),
    (7, "pct40"),
    (8, "pct50"),
    (9, "pct60"),
    (10, "pct70"),
    (11, "pct75"),
    (12, "pct80"),
    (13, "pct90"),
    (14, "horzStripe"),
    (15, "vertStripe"),
    (16, "reverseDiagStripe"),
    (17, "diagStripe"),
    (18, "horzCross"),
    (19, "diagCross"),
    (20, "thinHorzStripe"),
    (21, "thinVertStripe"),
    (22, "thinReverseDiagStripe"),
    (23, "thinDiagStripe"),
    (24, "thinHorzCross"),
    (25, "thinDiagCross"),
    (0x25, "pct12"),
    (0x26, "pct15"),
    (0x2b, "pct35"),
    (0x2c, "pct37"),
    (0x2e, "pct45"),
    (0x31, "pct55"),
    (0x33, "pct62"),
    (0x34, "pct65"),
    (0x39, "pct85"),
    (0x3a, "pct87"),
    (0x3c, "pct95"),
];
