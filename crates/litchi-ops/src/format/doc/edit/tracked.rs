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
    if let [(start, end)] = spans.as_slice()
        && start == end
    {
        return edit
            .insert_run(slot, *start, replacement)
            .map_err(|e| text_error(e, props));
    }
    // Later spans first. The replacement takes the first visible span's formatting.
    for (i, (from, to)) in spans.into_iter().enumerate().rev() {
        edit.replace_text(slot.span(from, to), if i == 0 { replacement } else { "" })
            .map_err(|e| text_error(e, props))?;
    }
    Ok(())
}
