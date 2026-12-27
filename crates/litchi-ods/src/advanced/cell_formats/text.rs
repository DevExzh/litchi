//! ODF text sections can be part of a numeric format.

use super::{Error, Event, Namespace, ResolveResult, ResolvedReader, invalid_error};
use crate::advanced::NUMBER;
use quick_xml::events::attributes::Attributes;

/// Consume one open `number:text-style` under the catalog reader's limits.
/// A single empty placeholder is Excel's `@`. Maps select numeric sections
/// and literal text can decorate either numbers or strings.
pub(super) fn read(reader: &mut ResolvedReader<'_>) -> Result<Option<&'static str>, Error> {
    let mut depth = 0usize;
    let mut placeholder = false;
    let mut plain = true;
    loop {
        let (ns, event) = reader.read_resolved_event()?;
        let open = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                plain &= !placeholder
                    && depth == 0
                    && ns == ResolveResult::Bound(Namespace(NUMBER.as_bytes()))
                    && tag.local_name().as_ref() == b"text-content";
                placeholder = true;
                depth += usize::from(open);
            },
            Event::End(_) if depth == 0 => return Ok((plain && placeholder).then_some("@")),
            Event::End(_) => depth -= 1,
            Event::Text(text) if text.iter().all(u8::is_ascii_whitespace) => {},
            Event::Eof => return Err(invalid_error("incomplete ODS text data style").into()),
            _ => plain = false,
        }
    }
}

/// Check only the referenced name. For large sheets stop at the body,
/// which cannot contain data styles. Common styles may follow their users.
pub(super) fn candidate(xml: &str, name: &str) -> bool {
    let mut rest = xml;
    if xml.len() > 128 * 1024
        && let Some((head, _)) = xml.split_once("<office:body")
    {
        rest = head;
    }
    // Skip runs of ordinary styles with the vectorized substring check.
    // Overlap blocks so a split local name is examined too.
    const MARK: &str = "text-style";
    while !rest.is_empty() {
        let end = rest.floor_char_boundary(512);
        let block = &rest[..end];
        if block.contains(MARK)
            && block
                .match_indices(MARK)
                .any(|(pos, _)| named_placeholder(&rest[pos + MARK.len()..], name))
        {
            return true;
        }
        if end == rest.len() {
            break;
        }
        rest = &rest[rest.floor_char_boundary(end - (MARK.len() - 1))..];
    }
    false
}

/// A positive match asks the namespace-aware reader to verify the style.
/// Rule out other names and mixed sections using only the opening tag
/// and the first child. Defer ambiguous markup to the reader.
fn named_placeholder(after: &str, name: &str) -> bool {
    if !after
        .as_bytes()
        .first()
        .is_some_and(u8::is_ascii_whitespace)
    {
        return false;
    }
    let Some((attrs, content)) = after.split_once('>') else {
        return true;
    };
    if !attrs.contains('&') && !attrs.contains(name) {
        return false;
    }
    for attr in Attributes::new(attrs, 0).with_checks(false) {
        let Ok(attr) = attr else { return true };
        if attr.key.local_name().as_ref() != b"name" {
            continue;
        }
        let Ok(value) = attr.normalized_value(quick_xml::XmlVersion::Explicit1_0) else {
            return true;
        };
        if value == name {
            let Some((first, tail)) = content.split_once('>') else {
                return true;
            };
            let tail = tail.trim_start();
            return first.contains("text-content")
                && (!first.ends_with('/') || !tail.starts_with('<') || tail.starts_with("</"));
        }
    }
    false
}
