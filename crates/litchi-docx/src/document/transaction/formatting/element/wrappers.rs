//! Resolve wrappers in the original part. A row or cell position counts the
//! elements exposed by the table reader, even inside multiple wrappers.

use super::{
    ElementStep, Position, Refusal, Result, Snapshot, bindings_at, checked_end, checked_start,
    not_found, refusal, scan_children, select_direct_child,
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
    let mut scope = bindings_at(snapshot.xml_bytes(), origin)?;
    let mut remaining = step.position().get();
    let mut selected = None;
    crate::namespace::scan_word_element_ranges_with_context_until(
        xml,
        &scope,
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
        let children = scan_children(&xml[start..end], local, &scope, Some(range.1 - start))?;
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
        scope = bindings_at(snapshot.xml_bytes(), origin + start)?;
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

// Resolve both scopes before inserting any bytes. Declarations on the moved
// root itself take precedence, including a local default namespace reset.
pub(super) fn retain_bindings(
    before: &Snapshot,
    from: usize,
    after: &Snapshot,
    to: usize,
    xml: std::sync::Arc<Vec<u8>>,
) -> Result<std::sync::Arc<Vec<u8>>> {
    use litchi_ooxml_common::mce::InScopeNamespaces;
    let limits = Default::default();
    let source = InScopeNamespaces::at_offset(before.xml_bytes(), from, &limits)
        .map_err(crate::Error::from)?;
    let target =
        InScopeNamespaces::at_offset(after.xml_bytes(), to, &limits).map_err(crate::Error::from)?;
    let mut missing = Vec::new();
    for (prefix, ns) in source.iter() {
        if target.namespace(prefix) != Some(ns) {
            missing.push((prefix.into(), ns.into()));
        }
    }
    if source.namespace(b"").is_none() && target.namespace(b"").is_some() {
        missing.push((b"".as_slice().into(), b"".as_slice().into()));
    }
    let scope = InScopeNamespaces::from_declarations(missing);
    match scope
        .make_self_contained(&xml, &limits)
        .map_err(crate::Error::from)?
    {
        std::borrow::Cow::Borrowed(_) => Ok(xml),
        std::borrow::Cow::Owned(bytes) => Ok(std::sync::Arc::new(bytes)),
    }
}

// A block control must retain a paragraph when its last block leaves,
// even in the middle of a story. Range markers are not blocks. An intact
// custom XML wrapper remains content in its own right.
impl super::Children {
    pub(super) fn empties_control(&self, parent: &super::ElementPath, child: usize) -> bool {
        matches!(parent.steps().last(), Some(ElementStep::ContentControl(_)))
            && !parent
                .steps()
                .iter()
                .any(|step| matches!(step, ElementStep::Paragraph(_)))
            && self.children.iter().enumerate().all(|(i, entry)| {
                i == child
                    || !matches!(
                        entry.2.as_deref(),
                        Some(b"p" | b"tbl" | b"sdt" | b"customXml" | b"altChunk")
                    )
            })
    }
}
