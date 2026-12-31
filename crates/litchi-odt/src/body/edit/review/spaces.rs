//! Keep a literal space at a new text boundary from being collapsed by Writer.
use super::{Body, BodyEdits, Ns, Result, xml};
use crate::body::xml::Prefixes;

// Inline wrappers and unselected change marks do not separate literal spaces.
fn transparent(p: &Prefixes, tag: &str) -> bool {
    matches!(
        p.resolve(xml::tag_name(tag).as_bytes()),
        Some((
            Ns::Text,
            b"span"
                | b"a"
                | b"change"
                | b"change-start"
                | b"change-end"
                | b"bookmark"
                | b"bookmark-start"
                | b"bookmark-end"
        ))
    )
}

fn collapses(p: &Prefixes, mut left: &str, previous: bool) -> bool {
    while left.ends_with('>') {
        let Some((rest, tag)) = left.rsplit_once('<') else {
            return false;
        };
        if !transparent(p, tag) {
            return !tag.starts_with('/')
                && matches!(
                    p.resolve(xml::tag_name(tag).as_bytes()),
                    Some((Ns::Text, b"p" | b"h"))
                );
        }
        left = rest;
    }
    if left.is_empty() {
        previous
    } else {
        left.ends_with(' ')
    }
}

fn leading(p: &Prefixes, mut right: &str) -> Option<usize> {
    let len = right.len();
    while right.starts_with('<') {
        let end = xml::tag_end(right.as_bytes(), 0)?;
        if !transparent(p, &right[..end]) {
            return None;
        }
        right = &right[end..];
    }
    right.starts_with(' ').then_some(len - right.len())
}

pub(super) fn protect_leading(p: &Prefixes, text: &mut String) {
    if let Some(at) = leading(p, text) {
        let mut space = String::new();
        p.tag(&mut space, "<", Ns::Text, "s", "/>");
        text.replace_range(at..at + 1, &space);
    }
}

pub(super) fn protect(edits: &mut BodyEdits, body: Body<'_>, first: usize) -> Result<()> {
    let content = body.content();
    let p = body.prefixes();
    let mut previous = false;
    let mut end = 0;
    let mut extra = Vec::new();
    // The ranges arrive in document order. Bound the search on both sides
    // by the adjacent edit so consecutive marks are visited just once.
    for i in first..edits.reviews.len() {
        let (range, fragment) = &edits.reviews[i];
        let left = collapses(
            p,
            content
                .get(end..range.start)
                .ok_or_else(super::unsupported)?,
            previous,
        );
        let inserted = std::str::from_utf8(fragment.bytes()).map_err(|_| super::unsupported())?;
        previous = collapses(p, inserted, left);
        end = range.end;
        let next = edits
            .reviews
            .get(i + 1)
            .map_or(content.len(), |e| e.0.start);
        if previous
            && let Some(offset) = leading(p, content.get(end..next).ok_or_else(super::unsupported)?)
        {
            extra.push(end + offset);
        }
    }
    if !extra.is_empty() {
        let mut space = String::new();
        p.tag(&mut space, "<", Ns::Text, "s", "/>");
        for at in extra {
            edits.replace_revision(body, at..at + 1, &space)?;
        }
        edits.reviews[first..].sort_unstable_by_key(|edit| edit.0.start);
    }
    Ok(())
}

/// Indentation after the last mark in a paragraph with no visible text is
/// ignored on input. After restoration it would become a trailing space.
pub(super) fn empty_suffix(parent: super::Node<'_>, span: &mut super::Range<usize>) {
    if !matches!(parent.kind(), super::Kind::Paragraph | super::Kind::Heading) {
        return;
    }
    let xml = parent.body().content();
    let range = parent.content_range();
    let Some(tail) = xml.get(span.end..range.end) else {
        return;
    };
    if !tail.bytes().all(|b| b.is_ascii_whitespace()) || !tail.contains('\n') {
        return;
    }
    let mut start = range.start;
    for child in parent.children() {
        if child.kind() != super::Kind::Frame
            || !xml[start..child.range().start].trim_ascii().is_empty()
        {
            return;
        }
        start = child.range().end;
    }
    if xml
        .get(start..span.start)
        .is_some_and(|s| s.trim_ascii().is_empty())
    {
        span.end = range.end;
    }
}
