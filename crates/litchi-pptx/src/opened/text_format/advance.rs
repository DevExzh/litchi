//! Advance controls belong to the slide, even when old readers see a
//! different transition effect. Touch only direct transition start tags.
use super::{Splices, children, element_scope, elements, guard, rewrite_start_tag};
use crate::{Result, transition::Transition};
use quick_xml::name::{Namespace, QName, ResolveResult};
use std::ops::Range;

pub(crate) fn sync_advance(
    xml: Vec<u8>,
    owner: Range<usize>,
    old: &Transition,
    new: &Transition,
    maximum: usize,
) -> Result<Vec<u8>> {
    let after = new.after().map(|ms| ms.get().to_string());
    let mut changes = Vec::new();
    if old.after() != new.after() {
        changes.push((b"advTm".as_slice(), after.as_deref().map(str::as_bytes)));
    }
    if old.click() != new.click() {
        changes.push((
            b"advClick".as_slice(),
            (!new.click()).then_some(b"0".as_slice()),
        ));
    }
    if changes.is_empty() {
        return Ok(xml);
    }
    let mut edits = Splices::new();
    let mut size = xml.len();
    let scope = crate::table::shape::navigation_scope(&xml, owner.start)?;
    let wrapper = elements(&xml, owner)?
        .pop()
        .ok_or_else(|| super::invalid("missing alternate transition owner"))?;
    let inherited = element_scope(&xml, &wrapper, &scope)?;
    for branch in children(&xml, &wrapper)? {
        if !matches!(branch.local(&xml), b"Choice" | b"Fallback") {
            continue;
        }
        let scope = element_scope(&xml, &branch, &inherited)?;
        let (ns, _) = scope.resolve_element(QName(branch.qname(&xml)));
        if !matches!(
            ns,
            ResolveResult::Bound(Namespace(
                b"http://schemas.openxmlformats.org/markup-compatibility/2006"
            ))
        ) {
            continue;
        }
        for node in children(&xml, &branch)? {
            if node.local(&xml) != b"transition"
                || !guard::member(&xml, &node, &scope, guard::Namespace::Presentation)?
            {
                continue;
            }
            let span = node.span.start..node.open_end;
            let tag = &xml[span.clone()];
            let updated = rewrite_start_tag(tag, &changes, node.empty)?;
            if tag != updated {
                size = (size - span.len()).saturating_add(updated.len());
                edits.replace(span, updated);
            }
        }
    }
    if size > maximum {
        return Err(crate::Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::OutputBytes),
            observed: size,
            maximum,
        });
    }
    if edits.0.is_empty() {
        return Ok(xml);
    }
    edits.apply(&xml)
}
