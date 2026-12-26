//! List identities: the first item of a list names it, later items continue it.
//!
//! Word shows no label at all for lists that continue an empty list, so the
//! identity has to sit on an item. Which item comes first is known only when
//! all edits have compiled.
use super::{Body, Ns, Splice, named, xml};
use crate::body::numbering::group_id;
use std::{collections::BTreeSet, ops::Range};

pub(super) fn identity(t: &str, group: u32, first: bool) -> String {
    if first {
        format!("xml:id=\"litchiList{group}\"")
    } else {
        format!("{t}:continue-list=\"litchiList{group}\"")
    }
}

/// Give each list its identity on the first remaining item. Does nothing
/// unless an edit adds, moves or removes an item. Such an edit also removes
/// the empty lists that carried the identity in earlier versions.
#[inline(never)]
pub(super) fn link(body: Body<'_>, splices: &mut Vec<Splice>) {
    let tree = body.tree();
    let mut tags: Vec<Range<usize>> = tree
        .numbered
        .iter()
        .filter(|w| w.group != 0)
        .map(|w| w.start as usize..w.open_end as usize)
        .collect();
    let content = body.content();
    let items = tags.len();
    tags.extend(tree.native_ids.iter().filter_map(|(id, start)| {
        group_id(id)?;
        let start = *start as usize;
        let end = xml::tag_end(content.as_bytes(), start)?;
        content[start..end].ends_with("/>").then_some(start..end)
    }));
    if tags.len() > items {
        litchi_core::sort::by_key(&mut tags, |tag| tag.start);
    }
    named::sort_splices(splices);
    let touched = splices.iter().any(|splice| {
        let next = tags.partition_point(|tag| tag.end <= splice.range.start);
        tags.get(next)
            .is_some_and(|tag| tag.start < splice.range.end)
            || splice.bytes.contains("litchiList")
    });
    if !touched {
        return;
    }
    let mut seen = BTreeSet::new();
    let mut linked = Vec::new();
    let mut at = 0;
    let mut keep = |tag: &Range<usize>, seen: &mut BTreeSet<u32>| {
        if let Some(bytes) = rewrite(body, &content[tag.clone()], seen) {
            linked.push(Splice {
                range: tag.clone(),
                start_tag: !bytes.is_empty(),
                bytes,
            });
        }
    };
    for splice in splices.iter_mut() {
        while let Some(tag) = tags.get(at).filter(|t| t.start < splice.range.start) {
            keep(tag, &mut seen);
            at += 1;
        }
        while tags.get(at).is_some_and(|t| t.start < splice.range.end) {
            at += 1;
        }
        relink(body, &mut splice.bytes, &mut seen);
    }
    for tag in &tags[at..] {
        keep(tag, &mut seen);
    }
    splices.append(&mut linked);
    splices.retain(|splice| content[splice.range.clone()] != splice.bytes);
}

/// Rewrite the list tags inside new or moved markup.
fn relink(body: Body<'_>, markup: &mut String, seen: &mut BTreeSet<u32>) {
    let mut out = String::new();
    let mut copied = 0;
    let mut at = 0;
    while let Some(found) = memchr::memmem::find(&markup.as_bytes()[at..], b"litchiList") {
        let found = at + found;
        at = found + 1;
        let Some(start) = markup[copied..found].rfind('<').map(|n| n + copied) else {
            continue;
        };
        let Some(end) = xml::tag_end(markup.as_bytes(), start).filter(|end| *end > found) else {
            continue;
        };
        at = end;
        if let Some(tag) = rewrite(body, &markup[start..end], seen) {
            out.push_str(&markup[copied..start]);
            out.push_str(&tag);
            copied = end;
        }
    }
    if copied != 0 {
        out.push_str(&markup[copied..]);
        *markup = out;
    }
}

/// The tag of one item with the right identity, nothing for an empty list
/// that only carried it, and `None` when the tag stays as it is.
fn rewrite(body: Body<'_>, tag: &str, seen: &mut BTreeSet<u32>) -> Option<String> {
    let prefixes = body.prefixes();
    if !prefixes.is(xml::tag_name(tag).as_bytes(), Ns::Text, "list") {
        return None;
    }
    let t = prefixes.prefix(Ns::Text);
    let named = xml::attribute_span(tag, "xml:id");
    let first = named.is_some();
    let (whole, value) =
        named.or_else(|| xml::attribute_span(tag, &format!("{t}:continue-list")))?;
    let group = group_id(&tag[value])?;
    if tag.ends_with("/>") {
        return (first && tag.matches('=').count() == 1).then(String::new);
    }
    if !tag.contains("litchi_") {
        return None;
    }
    let wanted = seen.insert(group);
    (wanted != first).then(|| {
        let mut out = tag.to_owned();
        out.replace_range(whole, &identity(t, group, wanted));
        out
    })
}
