//! Bounded element selection in a table or one of its fragments.

use litchi_core::xml::ReaderOrigin;
use quick_xml::events::Event;
use quick_xml::name::{NamespaceResolver, ResolveResult};
use quick_xml::reader::NsReader;

use super::{
    MAX_DEPTH, MAX_NODES, MAX_XML_BYTES, NamespaceContext, Span, invalid, is_drawingml, limit,
};
use crate::{Error, Result};

pub(super) fn scan_with_context(
    xml: &[u8],
    target: &[u8],
    context: Option<NamespaceContext<'_>>,
) -> Result<Vec<Span>> {
    let scope = context.map(NamespaceContext::resolver).transpose()?;
    scan_with_scope(xml, target, scope, context.is_none(), None)
}

/// [`scan_with_context`] with the scope at the start of `xml` already
/// resolved.
pub(super) fn scan_with_scope(
    xml: &[u8],
    target: &[u8],
    scope: Option<NamespaceResolver>,
    allow_fragment_fallback: bool,
    mut index: Option<&mut super::index::Builder>,
) -> Result<Vec<Span>> {
    enum ScanEvent {
        Start { local: Vec<u8>, matched: bool },
        Empty { matched: bool },
        End { local: Vec<u8> },
        Other,
        Forbidden,
        Eof,
    }

    if xml.len() > MAX_XML_BYTES {
        return Err(limit(
            crate::error::CodecLimitKind::XmlBytes,
            xml.len(),
            MAX_XML_BYTES,
        ));
    }
    #[cfg(test)]
    super::index::SCANS.with(|count| count.set(count.get() + 1));
    let mut reader = NsReader::from_reader(xml);
    if let Some(scope) = scope {
        *reader.resolver_mut() = scope;
    }
    let origin = ReaderOrigin::of(xml);
    let mut stack: Vec<(usize, Vec<u8>, bool)> = Vec::new();
    let mut fragment_prefix: Option<Option<Vec<u8>>> = None;
    let mut spans = Vec::new();
    let mut nodes = 0usize;

    loop {
        let start = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("table XML offset exceeds usize"))?;
        let event = reader
            .read_event()
            .map_err(|error| Error::Xml(error.to_string()))?;
        let end = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("table XML offset exceeds usize"))?;
        let event = {
            let (namespace, event) = reader.resolver().resolve_event(event);
            if let Some(index) = index.as_deref_mut() {
                index.event(
                    &event,
                    super::Namespaced::of(&namespace),
                    reader.resolver(),
                    start,
                    end,
                );
            }
            match event {
                Event::Start(element) => {
                    if fragment_prefix.is_none() && !matches!(namespace, ResolveResult::Bound(_)) {
                        fragment_prefix =
                            Some(element.name().prefix().map(|p| p.into_inner().to_vec()));
                    }
                    let matched = is_drawingml(
                        &namespace,
                        element.name(),
                        target,
                        &fragment_prefix,
                        allow_fragment_fallback,
                    );
                    ScanEvent::Start {
                        local: element.local_name().as_ref().to_vec(),
                        matched,
                    }
                },
                Event::Empty(element) => {
                    if fragment_prefix.is_none() && !matches!(namespace, ResolveResult::Bound(_)) {
                        fragment_prefix =
                            Some(element.name().prefix().map(|p| p.into_inner().to_vec()));
                    }
                    ScanEvent::Empty {
                        matched: is_drawingml(
                            &namespace,
                            element.name(),
                            target,
                            &fragment_prefix,
                            allow_fragment_fallback,
                        ),
                    }
                },
                Event::End(element) => ScanEvent::End {
                    local: element.local_name().as_ref().to_vec(),
                },
                Event::DocType(_) | Event::PI(_) => ScanEvent::Forbidden,
                Event::Eof => ScanEvent::Eof,
                _ => ScanEvent::Other,
            }
        };
        nodes = nodes
            .checked_add(1)
            .ok_or_else(|| invalid("table XML node count overflow"))?;
        if nodes > MAX_NODES {
            return Err(limit(
                crate::error::CodecLimitKind::XmlNodes,
                nodes,
                MAX_NODES,
            ));
        }

        match event {
            ScanEvent::Start { local, matched } => {
                let depth = stack
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| invalid("table XML depth overflow"))?;
                if depth > MAX_DEPTH {
                    return Err(limit(
                        crate::error::CodecLimitKind::XmlDepth,
                        depth,
                        MAX_DEPTH,
                    ));
                }
                stack.push((start, local, matched));
            },
            ScanEvent::Empty { matched } => {
                if matched {
                    spans.push(Span { start, end });
                }
            },
            ScanEvent::End { local: closing } => {
                let Some((open, local, matched)) = stack.pop() else {
                    return Err(invalid("table XML has an unexpected closing element"));
                };
                if local.as_slice() != closing.as_slice() {
                    return Err(invalid("table XML closing element does not match"));
                }
                if matched {
                    spans.push(Span { start: open, end });
                }
            },
            ScanEvent::Forbidden => return Err(invalid("table XML contains forbidden markup")),
            ScanEvent::Eof => break,
            ScanEvent::Other => {},
        }
    }
    if !stack.is_empty() {
        return Err(invalid("table XML is unterminated"));
    }
    Ok(spans)
}
