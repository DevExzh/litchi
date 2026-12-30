//! Shared projection of revision ranges. Positioned events can be inside a
//! change even when their text length is zero.
use super::{model::*, retained::Budget};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};

#[cfg(feature = "rtf")]
pub(super) fn deleted(item: &Inline) -> bool {
    item.run_properties()
        .and_then(|props| props.revision.as_ref())
        .is_some_and(|owner| owner.kind == RevisionKind::Deleted)
}

/// Text runs carry the deletion flag. Bare field controls and embedded
/// destinations would expose the original content without it.
#[cfg(feature = "rtf")]
pub(super) fn omit_from_rtf(item: &Inline, lost: &mut super::loss::Ledger) -> bool {
    if !matches!(
        item,
        Inline::Text { .. }
            | Inline::Tab(_)
            | Inline::Break { .. }
            | Inline::NoBreakHyphen(_)
            | Inline::SoftHyphen(_)
    ) && deleted(item)
    {
        lost.note(
            Category::TrackedChanges,
            "deleted fields and objects omitted",
        );
        return true;
    }
    false
}

#[cfg(feature = "rtf")]
pub(super) fn own_event(
    item: &mut Inline,
    owner: Option<&Revision>,
    budget: &mut Budget,
) -> Result<()> {
    if let Some(owner) = owner
        && item.run_properties().is_some_and(|p| p.revision.is_none())
    {
        budget.charge(owner.author.len())?;
        item.set_revision(Some(owner));
    }
    Ok(())
}

pub(super) fn finish(
    paragraph: &mut Paragraph,
    owner: Option<&Revision>,
    budget: &mut Budget,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    if let Some(owner) = owner {
        budget.charge(owner.author.len())?;
        paragraph.mark.revision = Some(owner.clone());
    }
    // The DOCX writer preserves these ranges. The native review editor
    // cannot resolve dependency-bearing wrappers or merge paragraph marks.
    for range in paragraph.revision_ranges().filter(|r| r.owner.is_some()) {
        if range.paragraph_mark
            || range.inlines.iter().any(|i| {
                matches!(
                    i,
                    Inline::FieldBegin(_)
                        | Inline::NoteReference { .. }
                        | Inline::Picture(_)
                        | Inline::Equation { .. }
                        | Inline::TextBox { .. }
                )
            })
        {
            rec.degraded(
                Category::TrackedChanges,
                Location::Document,
                Reason::NotYetSupported,
            )?;
        }
    }
    Ok(())
}
