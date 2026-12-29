//! Map a displayed paragraph assignment back to the stored UTF-16 spans.
use super::{BodyEdit, Doc, Position, Props, Result, Slot, run};
use litchi_doc::body_text::{Error::Refused, Refusal};
use litchi_doc::package::edit::Error as NativeError;

pub(super) fn text_error(error: NativeError, props: &Props<'_>) -> crate::Error {
    if matches!(error, NativeError::Body(Refused(Refusal::TrackedText))) {
        return run::refused(props, "text", "review the tracked text before replacing it");
    }
    error.into()
}

pub(super) fn replace(
    doc: &Doc,
    edit: &mut BodyEdit,
    view: Position,
    slot: Slot,
    new: &str,
    props: &Props<'_>,
) -> Result<()> {
    let Some(range) = doc.tracked_content(view)? else {
        return edit
            .replace_displayed_paragraph(slot, new)
            .map_err(|e| text_error(e, props));
    };
    replace_visible(doc, range, new, &mut |from, to, text| {
        if from == to {
            edit.insert_run(slot, from, text)
        } else {
            edit.replace_text(slot.span(from, to), text)
        }
        .map_err(|e| text_error(e, props))
    })
}

/// The body uses paragraph-relative offsets. Other stories translate the
/// same offsets to absolute CPs at the point of writing.
pub(super) fn replace_visible(
    doc: &Doc,
    range: litchi_doc::CpRange,
    new: &str,
    write: &mut dyn FnMut(u32, u32, &str) -> Result<()>,
) -> Result<()> {
    let reader = doc.parsed();
    let old = reader.current_text_in_range(range);
    let old = litchi_doc::parts::text::display_text_breaks(&old);
    if *old == *new {
        return Ok(());
    }
    // Keep equal neighbours (including tracked insertions) in their own runs.
    let prefix: usize = old
        .chars()
        .zip(new.chars())
        .take_while(|(a, b)| a == b)
        .map(|(c, _)| c.len_utf8())
        .sum();
    let suffix: usize = old[prefix..]
        .chars()
        .rev()
        .zip(new[prefix..].chars().rev())
        .take_while(|(a, b)| a == b)
        .map(|(c, _)| c.len_utf8())
        .sum();
    let units = |text: &str| u32::try_from(text.encode_utf16().count()).unwrap_or(u32::MAX);
    let spans = doc.stored_spans(
        range,
        units(&old[..prefix]),
        units(&old[..old.len() - suffix]),
    );
    let replacement = &new[prefix..new.len() - suffix];
    // Later spans first. The replacement takes the first visible span's formatting.
    for (i, (from, to)) in spans.into_iter().enumerate().rev() {
        write(from, to, if i == 0 { replacement } else { "" })?;
    }
    Ok(())
}

pub(super) fn read_only(node: &super::Node<'_>) -> Option<&'static str> {
    use super::super::spec::Kind;
    if node.doc.parsed().deleted_ranges().is_empty() {
        return None;
    }
    if node.top_kind() == Some(Kind::Comments) {
        Some("DOC comment text is read-only")
    } else if node.element_kind() == Kind::TextBox {
        Some("DOC text box text is read-only")
    } else {
        None
    }
}

// Only inspect definitions after a failed removal of a reference run.
fn tracked_note(doc: &litchi_doc::Document, range: litchi_doc::CpRange) -> bool {
    for read in [
        litchi_doc::Document::footnotes,
        litchi_doc::Document::endnotes,
    ] {
        let Ok(notes) = read(doc) else { continue };
        for note in notes {
            if range.contains(note.reference_position)
                && note
                    .paragraphs
                    .iter()
                    .flat_map(|p| p.iter_runs())
                    .any(|r| r.deletion_revision().is_some() || r.insertion_revision().is_some())
            {
                return true;
            }
        }
    }
    false
}

pub(super) fn removal_error(doc: &Doc, run: &litchi_doc::Run, error: NativeError) -> crate::Error {
    let error = crate::Error::from(error);
    if error.code() == crate::Code::UnsupportedCapability
        && doc.parsed().has_tracked_changes()
        && let Some(range) = run.cp_range()
        && doc.parsed().text_in_range(range).contains('\u{2}')
        && tracked_note(doc.parsed(), range)
    {
        return crate::Error::new(
            crate::Code::UnsupportedCapability,
            "remove the whole DOC footnote or endnote to include its tracked text",
        )
        .with_format(litchi_core::FileFormat::Doc);
    }
    error
}
