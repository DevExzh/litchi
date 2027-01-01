//! Restore Writer character formatting without editing a shared style.
use super::{BodyEdits, Error, Kind, Node, Ns, Result, direct_children, split, unsupported, xml};
use crate::body::Attribute;

pub(super) fn paragraph(edits: &mut BodyEdits, parent: Node<'_>, full: bool) -> Result<bool> {
    if !full || !matches!(parent.kind(), Kind::Paragraph | Kind::Heading) {
        return Ok(false);
    }
    let Some(style) = parent.automatic_style() else {
        return Ok(false);
    };
    let body = parent.body();
    let p = body.prefixes();
    let (tag, inner) = split(style.xml());
    // Detaching a mixed style can discard unrelated indentation, list
    // membership or page layout. The previous values cannot be inferred.
    if xml::attributes(tag).any(|(k, _)| {
        !matches!(
            p.resolve(k.as_bytes()),
            Some((Ns::Style, b"name" | b"parent-style-name" | b"family"))
        )
    }) || direct_children(inner)?
        .iter()
        .any(|(name, _)| !p.is(name.as_bytes(), Ns::Style, "text-properties"))
    {
        return Err(Error::Unsupported("review the paragraph in Writer because the previous paragraph settings are not recorded".into()));
    }
    if style.data().text.is_none() {
        return Ok(false);
    }
    edits
        .set_attribute(
            body,
            parent.id(),
            Attribute::StyleName,
            style.parent_name().map(|s| s.into_owned()),
        )
        .map_err(|_| unsupported())?;
    Ok(true)
}

/// Writer can move the format of several neighbouring changes into the style
/// of their paragraph. Removing one range then leaves the format in place.
pub(super) fn in_paragraph(parent: Node<'_>) -> bool {
    parent
        .automatic_style()
        .is_some_and(|style| style.data().text.is_some())
}

/// A named character style can wrap a second, direct character override.
/// Both must go when the old style is restored.
pub(super) fn without_override<'a>(parent: Node<'_>, text: &'a str) -> Result<&'a str> {
    let p = parent.body().prefixes();
    if !text.contains("span") {
        return Ok(text);
    }
    let children = direct_children(text)?;
    if !children
        .iter()
        .any(|(name, _)| p.is(name.as_bytes(), Ns::Text, "span"))
    {
        return Ok(text);
    }
    let [(_, range)] = children.as_slice() else {
        return Err(unsupported());
    };
    let (tag, inner) = split(text);
    if range.len() != text.len()
        || inner.contains(":span")
        || xml::attributes(tag).any(|(name, _)| !p.is(name.as_bytes(), Ns::Text, "style-name"))
    {
        return Err(unsupported());
    }
    Ok(inner)
}

/// In Writer a format change over deleted text can extend the saved style
/// into plain text at the very next deletion point. Reuse only a complete,
/// style-only span. Never duplicate identities or other attributes.
pub(super) fn saved_span<'a>(body: super::Body<'_>, inner: &'a str) -> Result<Option<&'a str>> {
    let p = body.prefixes();
    let parts = direct_children(inner)?;
    let [(first, _), (second, deletion)] = parts.as_slice() else {
        return Ok(None);
    };
    if !p.is(first.as_bytes(), Ns::Text, "format-change")
        || !p.is(second.as_bytes(), Ns::Text, "deletion")
    {
        return Ok(None);
    }
    let (_, content) = split(&inner[deletion.clone()]);
    let blocks = direct_children(content)?;
    let [(info, _), (name, paragraph)] = blocks.as_slice() else {
        return Ok(None);
    };
    if !p.is(info.as_bytes(), Ns::Office, "change-info") || !p.is(name.as_bytes(), Ns::Text, "p") {
        return Ok(None);
    }
    let (_, run) = split(&content[paragraph.clone()]);
    let spans = direct_children(run)?;
    let [(tag, range)] = spans.as_slice() else {
        return Ok(None);
    };
    let (start, text) = split(run);
    Ok((range.len() == run.len()
        && p.is(tag.as_bytes(), Ns::Text, "span")
        && !text.is_empty()
        && !text.contains('<')
        && xml::attribute(start, p, Ns::Text, "style-name").is_some()
        && xml::attributes(start).count() == 1)
        .then_some(start))
}
