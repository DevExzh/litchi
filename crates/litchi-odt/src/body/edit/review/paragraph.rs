//! Writer joins a deleted paragraph break using the surviving prefix's
//! style. Without a prefix, the last saved paragraph supplies the style.
use super::{
    BodyEdits, Kind, Node, Ns, Range, Result, apply_attribute, direct_children, end_tag, split,
    unsupported, xml,
};
use crate::body::Attribute;

pub(super) fn accept_break(
    edits: &mut BodyEdits,
    parent: Node<'_>,
    span: &mut Range<usize>,
    deletion: &str,
) -> Result<Option<String>> {
    if !matches!(parent.kind(), Kind::Paragraph | Kind::Heading)
        || (span.start != parent.content_range().start && !deletion.contains("list"))
    {
        return Ok(None);
    }
    let body = parent.body();
    let p = body.prefixes();
    let (_, inner) = split(deletion);
    let blocks = direct_children(inner)?;
    // The first child holds review metadata. One saved paragraph alone
    // has no paragraph boundary to join.
    if blocks.len() >= 3
        && p.is(blocks[1].0.as_bytes(), Ns::Text, "list")
        && parent.children().any(|n| {
            n.kind() == Kind::Frame
                && n.raw_attribute(Ns::Text, "anchor-type").as_deref() == Some("paragraph")
        })
    {
        return Err(litchi_core::Error::Unsupported(
            "review the list deletion in Writer to determine which paragraph owns the picture anchor".into()
        ));
    }
    if blocks.len() < 3 || span.start != parent.content_range().start {
        return Ok(None);
    }
    let (name, last) = blocks.last().ok_or_else(unsupported)?;
    if !matches!(p.resolve(name.as_bytes()), Some((Ns::Text, b"p" | b"h"))) {
        return Ok(None);
    }
    let (tag, _) = split(&inner[last.clone()]);
    let style = xml::attribute(tag, p, Ns::Text, "style-name");
    if parent.kind() == Kind::Heading
        && p.is(name.as_bytes(), Ns::Text, "p")
        && *span == parent.content_range()
    {
        let mut open = parent.start_tag().to_owned();
        open.replace_range(1..1 + xml::tag_name(parent.start_tag()).len(), name);
        apply_attribute(&mut open, p, Ns::Text, "outline-level", None);
        apply_attribute(&mut open, p, Ns::Text, "style-name", style.as_deref());
        *span = parent.range();
        return Ok(Some(format!("{open}{}", end_tag(&open))));
    }
    if parent.style_name() != style {
        edits
            .set_attribute(
                body,
                parent.id(),
                Attribute::StyleName,
                style.map(|v| v.into_owned()),
            )
            .map_err(|_| unsupported())?;
    }
    Ok(None)
}

/// Drawings anchored to this paragraph as a whole that start before `end`.
pub(super) fn anchored(parent: Node<'_>, end: usize) -> Result<Vec<Range<usize>>> {
    let p = parent.body().prefixes();
    let start = parent.content_range().start;
    let text = &parent.body().content()[start..end];
    Ok(direct_children(text)?
        .into_iter()
        .filter(|(name, range)| {
            matches!(p.resolve(name.as_bytes()), Some((Ns::Draw, _)))
                && xml::attribute(split(&text[range.clone()]).0, p, Ns::Text, "anchor-type")
                    .as_deref()
                    == Some("paragraph")
        })
        .map(|(_, range)| start + range.start..start + range.end)
        .collect())
}

/// Whether only drawings of the paragraph itself precede `end`.
pub(super) fn blank_before(parent: Node<'_>, end: usize) -> Result<bool> {
    let mut at = parent.content_range().start;
    let xml = parent.body().content();
    for range in anchored(parent, end)? {
        if !xml[at..range.start].trim_ascii().is_empty() {
            return Ok(false);
        }
        at = range.end;
    }
    Ok(xml[at..end].trim_ascii().is_empty())
}

/// Whether the markup holds the marks of other changes.
pub(super) fn has_changes(body: crate::body::Body<'_>, xml: &str) -> bool {
    xml.split('<').skip(1).any(|tag| {
        matches!(
            body.prefixes().resolve(xml::tag_name(tag).as_bytes()),
            Some((Ns::Text, b"change" | b"change-start" | b"change-end"))
        )
    })
}
