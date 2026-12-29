//! Resolve wrappers in the original part. A row or cell position counts the
//! elements exposed by the table reader, even inside multiple wrappers.

use super::{
    ElementStep, Position, Refusal, Result, Snapshot, bindings_at, checked_end, checked_start,
    element_children, not_found, refusal, select_direct_child,
};
use crate::content_control::Kind;
use crate::document::BlockContentControl;
use crate::document::transaction::select_direct_child_with_context;
use crate::parts::memo::RawPositions;

pub(super) fn body_wrapper(snapshot: &Snapshot, position: Position) -> Result<(usize, usize)> {
    let xml = snapshot.xml_bytes();
    let body = select_direct_child(
        xml,
        b"document",
        b"body",
        Position::new(0),
        Refusal::BlockNotFound,
    )
    .map_err(refusal)?;
    let start = checked_start(body, "body")?;
    let wrapper = select_direct_child_with_context(
        &xml[start..checked_end(body, "body")?],
        b"body",
        b"customXml",
        position,
        Refusal::BlockNotFound,
        &bindings_at(xml, start)?,
    )
    .map_err(refusal)?;
    Ok((
        start + checked_start(wrapper, "wrapper")?,
        start + checked_end(wrapper, "wrapper")?,
    ))
}

pub(super) fn grid_child(
    snapshot: &Snapshot,
    origin: usize,
    xml: &[u8],
    root: &[u8],
    step: ElementStep,
) -> Result<(usize, usize)> {
    let mut remaining = step.position().get();
    let mut selected = None;
    crate::namespace::scan_word_element_ranges_with_context_until(
        xml,
        &bindings_at(snapshot.xml_bytes(), origin)?,
        &[step.local()],
        |_| {
            let skip = remaining != 0;
            remaining = remaining.saturating_sub(1);
            skip
        },
        |_, start, len, _| {
            selected = Some((start as usize, start as usize + len as usize));
            Ok(std::ops::ControlFlow::Break(()))
        },
    )?;
    let range = selected.ok_or_else(not_found)?;
    // Only follow ancestors of the selected span. A locked sibling must
    // neither block an edit nor change its address.
    let (mut start, mut end) = (0, xml.len());
    let mut local = root;
    loop {
        let scope = bindings_at(snapshot.xml_bytes(), origin + start)?;
        let children = element_children(&xml[start..end], local, &scope)?;
        let (a, b, name) = children
            .children
            .into_iter()
            .find(|(a, b, _)| start + *a <= range.0 && range.1 <= start + *b)
            .ok_or_else(not_found)?;
        end = start + b;
        start += a;
        if (start, end) == range && local != b"sdt" {
            return Ok(range);
        }
        local = match (local, name.as_deref()) {
            (b"sdt", Some(b"sdtContent")) => b"sdtContent",
            (b"sdt", _) => return Err(not_found()),
            (_, Some(b"customXml")) => b"customXml",
            (_, Some(b"sdt")) => {
                check_control(snapshot, origin + start, origin + end)?;
                b"sdt"
            },
            _ => return Err(refusal(Refusal::ComplexContent)),
        }
    }
}

// The last paragraph belongs to the cell even when custom XML wraps it.
// Moving it between wrappers in the same cell keeps that invariant.
pub(super) fn last_in_cell(
    snapshot: &Snapshot,
    parent: &super::ElementPath,
    children: &super::Children,
    destination: Option<&super::ElementPath>,
) -> Result<bool> {
    let outside_wrapper = |step: &ElementStep| !matches!(step, ElementStep::CustomXml(_));
    let Some(index) = parent.steps().iter().rposition(outside_wrapper) else {
        return Ok(false);
    };
    let owner = &parent.steps()[..=index];
    if !matches!(owner.last(), Some(ElementStep::Cell(_)))
        || destination.is_some_and(|path| {
            path.steps().starts_with(owner)
                && !path.steps()[owner.len()..].iter().any(outside_wrapper)
        })
    {
        return Ok(false);
    }
    if owner.len() == parent.steps().len() && children.count(b"customXml") == 0 {
        return Ok(children.count(b"p") == 1);
    }
    let range = super::locate_path(snapshot, owner, true)?;
    let blocks = crate::Blocks::index(
        snapshot.shared_xml()?,
        range.start as u32,
        (range.end - range.start) as u32,
        &bindings_at(snapshot.xml_bytes(), range.start)?,
        crate::document::ContainerRoot::CELL,
        RawPositions::Preserved,
    )?;
    Ok(blocks
        .iter()
        .filter(|block| block.paragraph().is_some())
        .take(2)
        .count()
        < 2)
}

pub(super) fn check_control(snapshot: &Snapshot, start: usize, end: usize) -> Result<()> {
    let control = BlockContentControl::new(
        snapshot.shared_xml()?,
        start as u32,
        (end - start) as u32,
        bindings_at(snapshot.xml_bytes(), start)?.into(),
        RawPositions::Preserved,
    );
    let details = control.details()?;
    if control.lock()?.locks_content()
        || details.bound
        || details.showing_placeholder
        || !matches!(
            control.kind()?,
            Kind::RichText | Kind::Group | Kind::RepeatingItem | Kind::RepeatingSection
        )
    {
        return Err(crate::Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "edit wrapped content",
            "the enclosing content control restricts its content, edit the control in Word",
        )
        .into());
    }
    Ok(())
}

pub(super) fn check_destination(snapshot: &Snapshot, path: &super::ElementPath) -> Result<()> {
    for (i, step) in path.steps().iter().enumerate() {
        if matches!(step, ElementStep::ContentControl(_)) {
            let control = super::locate(snapshot, &path.steps()[..=i])?;
            check_control(snapshot, control.start, control.end)?;
        }
    }
    Ok(())
}
