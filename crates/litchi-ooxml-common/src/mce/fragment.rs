//! Making one element span of a processed part parse standalone.
//!
//! The markup-compatibility writer used to re-declare every in-scope namespace
//! binding on every start tag it emitted, so any element span of the processed
//! buffer happened to be namespace self-contained and a consumer could slice an
//! inner element out of it and parse that range on its own. The writer now
//! declares each namespace once, where XML requires it, which makes the
//! processed part 16x smaller on real producer output and leaves an inner span
//! carrying only the declarations its own subtree makes.
//!
//! This module restores the property **at the slice boundary** instead: one
//! bounded walk of the bytes before the span collects the declarations the span
//! inherits, and [`InScopeNamespaces::make_self_contained`] re-declares exactly
//! those on the span's own root element. That is the shape the crate's
//! already-hardened slicing sites use (`litchi-xlsb`'s drawing-anchor transfer,
//! `litchi-docx`'s section inventory and settings extensions), generalized so
//! every consumer can share one implementation and one set of bounds.

use std::borrow::Cow;

use litchi_core::xml::ReaderOrigin;
use memchr::memmem;
use quick_xml::events::{BytesStart, Event};
use quick_xml::reader::Reader;

use super::model::{Error, LimitKind, Limits};
use crate::private::BindingTracker;
use crate::xml::attributes::BytesStartExt as _;

type R<T> = Result<T, Error>;

fn bad(message: impl Into<String>) -> Error {
    Error::NonConformant(message.into())
}

fn limit(kind: LimitKind, observed: usize, maximum: usize) -> Error {
    Error::LimitExceeded {
        kind,
        observed,
        maximum,
    }
}

fn limit_lower_bound(kind: LimitKind, maximum: usize) -> Error {
    // The checked arithmetic which reached this path overflowed, so the
    // exact observation is unavailable. Report the saturated usize bound.
    limit(kind, usize::MAX, maximum)
}

fn xerr(error: impl std::fmt::Display) -> Error {
    Error::Xml(error.to_string())
}

fn reserve_exact<T>(values: &mut Vec<T>, additional: usize, resource: &'static str) -> R<()> {
    values
        .try_reserve_exact(additional)
        .map_err(|source| Error::Allocation { resource, source })
}

/// The namespace declarations in scope at one point of an XML document.
///
/// Ordered innermost binding first, each prefix appearing at most once, with
/// the reserved `xml` and `xmlns` prefixes and any prefix left undeclared
/// (`xmlns=""`) excluded. An empty prefix is the default namespace.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct InScopeNamespaces {
    bindings: Vec<(Box<[u8]>, Box<[u8]>)>,
}

impl InScopeNamespaces {
    /// Collect the declarations in scope at `offset` of `document`.
    ///
    /// `offset` names the first byte of an element's start tag; the walk stops
    /// before the event that begins there, so the result is exactly what that
    /// element inherits from its ancestors, without its own declarations.
    ///
    /// The walk is bounded by `limits`: `max_depth` caps element nesting and
    /// `max_namespace_bindings` caps how many distinct prefixes are returned.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Xml`] when `document` is not well formed before
    /// `offset`, [`Error::NonConformant`] when a namespace declaration is
    /// invalid or `offset` is outside `document`, [`Error::LimitExceeded`] when
    /// a bound in `limits` is reached, and [`Error::Allocation`] when a bounded
    /// buffer cannot be reserved.
    pub fn at_offset(document: &[u8], offset: usize, limits: &Limits) -> R<Self> {
        let head = document
            .get(..offset)
            .ok_or_else(|| bad("fragment offset is outside the document"))?;
        // A document with no declaration before the span binds nothing, so the
        // span already carries every binding it can use.
        if memmem::find(head, b"xmlns").is_none() {
            return Ok(Self::default());
        }
        // Real producer parts declare every prefix on the part's root element.
        // When no `xmlns` occurs between the root start tag and the span, no
        // element between them declares anything, so the root's own
        // declarations are the complete in-scope set and the structural walk
        // below is not needed.
        // Producers also declare prefixes on extension elements; those
        // declarations go out of scope where such an element ends, so an
        // element that closes before `offset` leaves the root's set intact.
        if let Some(root) = root_start_tag_end(document)?
            && root <= offset
            && declarations_closed(document, root, offset, limits)
        {
            return Self::from_tracker(&root_tracker(document, limits)?, limits);
        }
        Self::from_tracker(&walked_tracker(document, offset, limits)?, limits)
    }

    /// Build from declarations a caller already resolved, innermost first and
    /// each prefix at most once.
    ///
    /// This is the shape [`in_scope_declarations`](crate::private::in_scope_declarations)
    /// returns, so a consumer that already walked the document with its own
    /// namespace-aware reader re-uses that walk instead of paying for a second
    /// one here.
    #[must_use]
    pub fn from_declarations(bindings: Vec<(Box<[u8]>, Box<[u8]>)>) -> Self {
        Self { bindings }
    }

    fn from_tracker(tracker: &BindingTracker, limits: &Limits) -> R<Self> {
        let mut bindings: Vec<(Box<[u8]>, Box<[u8]>)> = Vec::new();
        let mut error = None;
        tracker.for_each_in_scope(|prefix, namespace| {
            if error.is_some() {
                return;
            }
            if bindings.len() >= limits.max_namespace_bindings {
                error = Some(limit(
                    LimitKind::NamespaceBindings,
                    bindings.len().checked_add(1).unwrap_or(usize::MAX),
                    limits.max_namespace_bindings,
                ));
                return;
            }
            if let Err(failure) = reserve_exact(&mut bindings, 1, "MCE in-scope namespaces") {
                error = Some(failure);
                return;
            }
            bindings.push((prefix.into(), namespace.into()));
        });
        match error {
            Some(failure) => Err(failure),
            None => Ok(Self { bindings }),
        }
    }

    /// Whether no declaration is in scope.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.bindings.is_empty()
    }

    /// How many distinct prefixes are in scope.
    #[must_use]
    pub fn len(&self) -> usize {
        self.bindings.len()
    }

    /// Visit each binding as `(prefix, namespace)`, innermost first.
    ///
    /// An empty prefix is the default namespace.
    pub fn iter(&self) -> impl Iterator<Item = (&[u8], &[u8])> {
        self.bindings
            .iter()
            .map(|(prefix, namespace)| (prefix.as_ref(), namespace.as_ref()))
    }

    /// The namespace bound to `prefix`, if any. An empty prefix is the default.
    #[must_use]
    pub fn namespace(&self, prefix: &[u8]) -> Option<&[u8]> {
        self.bindings
            .iter()
            .find(|(candidate, _)| candidate.as_ref() == prefix)
            .map(|(_, namespace)| namespace.as_ref())
    }

    /// Copy `fragment` with every inherited binding it does not declare itself
    /// re-declared on its root element.
    ///
    /// The fragment is returned borrowed when nothing has to be added, which is
    /// the case whenever no declaration is in scope or the root already
    /// re-binds every one of them.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Xml`] when `fragment` is not well formed,
    /// [`Error::NonConformant`] when it does not begin with an element,
    /// [`Error::LimitExceeded`] when the result would exceed
    /// `limits.max_output_bytes`, and [`Error::Allocation`] when the result
    /// cannot be reserved.
    pub fn make_self_contained<'a>(&self, fragment: &'a [u8], limits: &Limits) -> R<Cow<'a, [u8]>> {
        if self.bindings.is_empty() {
            return Ok(Cow::Borrowed(fragment));
        }
        let (insertion, declared) = root_insertion_point(fragment)?;
        let missing: Vec<&(Box<[u8]>, Box<[u8]>)> = self
            .bindings
            .iter()
            .filter(|(prefix, _)| !declared.iter().any(|candidate| candidate == prefix))
            .collect();
        if missing.is_empty() {
            return Ok(Cow::Borrowed(fragment));
        }
        let mut extra = 0usize;
        for (prefix, namespace) in &missing {
            // ` xmlns` + optional `:` + prefix + `="` + namespace + `"`.
            let declaration = b" xmlns=\"\"".len()
                + usize::from(!prefix.is_empty())
                + prefix.len()
                + escaped_len(namespace);
            extra = extra.checked_add(declaration).ok_or_else(|| {
                limit_lower_bound(LimitKind::OutputBytes, limits.max_output_bytes)
            })?;
        }
        let total = fragment
            .len()
            .checked_add(extra)
            .ok_or_else(|| limit_lower_bound(LimitKind::OutputBytes, limits.max_output_bytes))?;
        if total > limits.max_output_bytes {
            return Err(limit(
                LimitKind::OutputBytes,
                total,
                limits.max_output_bytes,
            ));
        }
        let mut out = Vec::new();
        reserve_exact(&mut out, total, "MCE self-contained fragment")?;
        out.extend_from_slice(&fragment[..insertion]);
        for (prefix, namespace) in missing {
            out.extend_from_slice(b" xmlns");
            if !prefix.is_empty() {
                out.push(b':');
                out.extend_from_slice(prefix);
            }
            out.extend_from_slice(b"=\"");
            escape_into(&mut out, namespace);
            out.push(b'"');
        }
        out.extend_from_slice(&fragment[insertion..]);
        Ok(Cow::Owned(out))
    }
}

/// `document[start .. start + len]`, re-declared so that it parses standalone.
///
/// `start` must be the first byte of an element's start tag inside `document`
/// and `len` its complete span. Every namespace prefix the element inherits and
/// does not re-bind itself is added to its own start tag, so every qualified
/// name in the span resolves to the namespace it resolves to in `document`.
///
/// # Errors
///
/// Returns [`Error::NonConformant`] when the range is outside `document` or
/// does not begin with an element, [`Error::Xml`] when `document` is not well
/// formed before the range, [`Error::LimitExceeded`] when a bound in `limits`
/// is reached, and [`Error::Allocation`] when a bounded buffer cannot be
/// reserved.
pub fn self_contained_fragment<'a>(
    document: &'a [u8],
    start: usize,
    len: usize,
    limits: &Limits,
) -> R<Cow<'a, [u8]>> {
    let end = start
        .checked_add(len)
        .ok_or_else(|| bad("fragment range overflows the document"))?;
    let fragment = document
        .get(start..end)
        .ok_or_else(|| bad("fragment range is outside the document"))?;
    if fragment.first() != Some(&b'<') {
        return Err(bad("fragment does not begin with an element"));
    }
    InScopeNamespaces::at_offset(document, start, limits)?.make_self_contained(fragment, limits)
}

/// The end offset of the document's first start tag, or `None` when it has no
/// element at all.
fn root_start_tag_end(document: &[u8]) -> R<Option<usize>> {
    let mut reader = Reader::from_reader(document);
    reader.config_mut().trim_text(false);
    let origin = ReaderOrigin::of(document);
    let mut buffer = Vec::new();
    loop {
        match reader.read_event_into(&mut buffer).map_err(xerr)? {
            Event::Start(_) | Event::Empty(_) => {
                return origin
                    .offset(reader.buffer_position())
                    .map(Some)
                    .ok_or_else(|| bad("document offset does not fit usize"));
            },
            Event::Eof => return Ok(None),
            _ => {},
        }
        buffer.clear();
    }
}

/// Whether every start tag between `root` and `offset` that could declare a
/// namespace belongs to an element that ends before `offset`.
///
/// Without comments, CDATA sections and processing instructions in that
/// range, every `<` there starts a tag, since neither character data nor an
/// attribute value holds a raw `<`; so the nearest `<` before an `xmlns`
/// occurrence starts the tag holding it, or the occurrence is character
/// data. Any doubt, including malformed markup, answers `false`, and the
/// caller walks the document instead.
fn declarations_closed(document: &[u8], root: usize, offset: usize, limits: &Limits) -> bool {
    let Some(range) = document.get(root..offset) else {
        return false;
    };
    if memmem::find(range, b"xmlns").is_none() {
        return true;
    }
    if memmem::find(range, b"<!").is_some() || memmem::find(range, b"<?").is_some() {
        return false;
    }
    let mut from = root;
    loop {
        let Some(head) = document.get(from..offset) else {
            return false;
        };
        let Some(found) = memmem::find(head, b"xmlns") else {
            return true;
        };
        let at = from.saturating_add(found);
        let Some(open) = document
            .get(from..at)
            .and_then(|before| memchr::memrchr(b'<', before))
            .map(|relative| from.saturating_add(relative))
        else {
            from = at.saturating_add(b"xmlns".len());
            continue;
        };
        match element_end(document, open, at, limits) {
            Some(Markup::Before) => from = at.saturating_add(b"xmlns".len()),
            Some(Markup::Element(end)) if end <= offset => from = end,
            _ => return false,
        }
    }
}

/// Where the markup holding an `xmlns` occurrence leaves its scope.
enum Markup {
    /// The tag at the `<` ends before the occurrence, which is character data.
    Before,
    /// The occurrence is in this element's start tag; its declarations go out
    /// of scope at this offset, the end of the element.
    Element(usize),
}

/// Classify the tag starting at `open` against the occurrence at `at`.
/// `None` for an end tag holding it, malformed markup or overly deep content.
fn element_end(document: &[u8], open: usize, at: usize, limits: &Limits) -> Option<Markup> {
    let mut reader = Reader::from_reader(document.get(open..)?);
    reader.config_mut().trim_text(false);
    let end = |reader: &Reader<&[u8]>| {
        usize::try_from(reader.buffer_position())
            .ok()
            .and_then(|end| open.checked_add(end))
    };
    let start = reader.read_event().ok()?;
    let tag = end(&reader)?;
    if tag <= at {
        return Some(Markup::Before);
    }
    match start {
        Event::Empty(_) => return Some(Markup::Element(tag)),
        Event::Start(_) => {},
        _ => return None,
    }
    let mut depth = 1usize;
    loop {
        match reader.read_event().ok()? {
            Event::Start(_) => {
                depth = depth.checked_add(1)?;
                if depth > limits.max_depth {
                    return None;
                }
            },
            Event::End(_) => {
                depth -= 1;
                if depth == 0 {
                    return Some(Markup::Element(end(&reader)?));
                }
            },
            Event::Eof => return None,
            _ => {},
        }
    }
}

/// A tracker holding only the document root's own declarations.
fn root_tracker(document: &[u8], limits: &Limits) -> R<BindingTracker> {
    let mut reader = Reader::from_reader(document);
    reader.config_mut().trim_text(false);
    let mut tracker = BindingTracker::new();
    let mut buffer = Vec::new();
    loop {
        match reader.read_event_into(&mut buffer).map_err(xerr)? {
            Event::Start(element) | Event::Empty(element) => {
                push(&mut tracker, &element, limits)?;
                return Ok(tracker);
            },
            Event::Eof => return Ok(tracker),
            _ => {},
        }
        buffer.clear();
    }
}

/// A tracker holding the declarations in scope at `offset`.
fn walked_tracker(document: &[u8], offset: usize, limits: &Limits) -> R<BindingTracker> {
    let mut reader = Reader::from_reader(document);
    let origin = ReaderOrigin::of(document);
    reader.config_mut().trim_text(false);
    let mut tracker = BindingTracker::new();
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    loop {
        let position = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| bad("document offset does not fit usize"))?;
        if position >= offset {
            return Ok(tracker);
        }
        match reader.read_event_into(&mut buffer).map_err(xerr)? {
            Event::Start(element) => {
                depth = depth
                    .checked_add(1)
                    .ok_or_else(|| limit_lower_bound(LimitKind::Depth, limits.max_depth))?;
                if depth > limits.max_depth {
                    return Err(limit(LimitKind::Depth, depth, limits.max_depth));
                }
                push(&mut tracker, &element, limits)?;
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(|| bad("unexpected end"))?;
                tracker.pop();
            },
            Event::Eof => return Ok(tracker),
            _ => {},
        }
        buffer.clear();
    }
}

fn push(tracker: &mut BindingTracker, element: &BytesStart<'_>, limits: &Limits) -> R<()> {
    tracker
        .push(element)
        .map_err(|error| bad(format!("invalid namespace: {error}")))?;
    if tracker.declaration_count() > limits.max_namespace_bindings {
        return Err(limit(
            LimitKind::NamespaceBindings,
            tracker.declaration_count(),
            limits.max_namespace_bindings,
        ));
    }
    Ok(())
}

/// Where a declaration may be inserted into a fragment's root start tag, and
/// the prefixes that tag already declares.
fn root_insertion_point(fragment: &[u8]) -> R<(usize, Vec<Box<[u8]>>)> {
    let mut reader = Reader::from_reader(fragment);
    let origin = ReaderOrigin::of(fragment);
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    loop {
        let event = reader.read_event_into(&mut buffer).map_err(xerr)?;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(element) | Event::Empty(element) => {
                let end = origin
                    .offset(reader.buffer_position())
                    .ok_or_else(|| bad("fragment offset does not fit usize"))?;
                // The tag ends with `>`, and `/>` when it is an empty element.
                let closing = if empty { 2 } else { 1 };
                let insertion = end
                    .checked_sub(closing)
                    .ok_or_else(|| bad("fragment root start tag is truncated"))?;
                let mut declared = Vec::new();
                for attribute in element.unchecked_attributes() {
                    let Ok(attribute) = attribute else {
                        break;
                    };
                    let key = attribute.key.into_inner();
                    if key == b"xmlns" {
                        reserve_exact(&mut declared, 1, "MCE fragment declarations")?;
                        declared.push(Box::default());
                    } else if let Some(prefix) = key.strip_prefix(b"xmlns:".as_slice()) {
                        reserve_exact(&mut declared, 1, "MCE fragment declarations")?;
                        declared.push(prefix.into());
                    }
                }
                return Ok((insertion, declared));
            },
            Event::Eof => return Err(bad("fragment does not begin with an element")),
            Event::Decl(_) | Event::Comment(_) | Event::Text(_) => {},
            _ => return Err(bad("fragment does not begin with an element")),
        }
        buffer.clear();
    }
}

/// How many bytes a namespace URI occupies once quoted as an attribute value.
///
/// The tracker keeps the declaration's bytes exactly as the source wrote them
/// between its quotes, so they are already in attribute-value form: a `&` is
/// already the start of a reference and must not be escaped a second time, and
/// a whitespace character normalizes the same way here as it did there. Only a
/// literal `"`, legal inside a single-quoted source declaration, has to change
/// so that the rewritten declaration can use double quotes.
fn escaped_len(value: &[u8]) -> usize {
    value.iter().fold(0usize, |total, byte| {
        total.saturating_add(if *byte == b'"' { b"&quot;".len() } else { 1 })
    })
}

fn escape_into(out: &mut Vec<u8>, value: &[u8]) {
    for byte in value {
        if *byte == b'"' {
            out.extend_from_slice(b"&quot;");
        } else {
            out.push(*byte);
        }
    }
}

#[cfg(test)]
mod limit_lower_bound_tests {
    use super::{Error, LimitKind};

    #[test]
    fn arithmetic_overflow_reports_saturated_observation() {
        assert!(matches!(
            super::limit_lower_bound(LimitKind::OutputBytes, 10),
            Error::LimitExceeded {
                kind: LimitKind::OutputBytes,
                observed: usize::MAX,
                maximum: 10,
            }
        ));
    }
}

#[cfg(test)]
mod closed_declaration_tests {
    use super::{InScopeNamespaces, Limits, walked_tracker};

    /// The in-scope set at every start tag equals the full walk's.
    fn agrees_with_the_walk(document: &str) {
        let limits = Limits::default();
        let bytes = document.as_bytes();
        for (offset, _) in document.match_indices('<') {
            if bytes
                .get(offset + 1)
                .is_some_and(|byte| matches!(byte, b'/' | b'!' | b'?'))
            {
                continue;
            }
            let walked = walked_tracker(bytes, offset, &limits)
                .and_then(|tracker| InScopeNamespaces::from_tracker(&tracker, &limits))
                .expect("walk");
            let fast = InScopeNamespaces::at_offset(bytes, offset, &limits).expect("fast path");
            assert_eq!(fast, walked, "offset {offset} of {document}");
        }
    }

    #[test]
    fn closed_extension_declarations_leave_the_root_bindings() {
        agrees_with_the_walk(
            r#"<p:sld xmlns:p="urn:p" xmlns:a="urn:a"><p:ext><a14:x xmlns:a14="urn:14"><a14:y/></a14:x></p:ext><a:tbl><a:tr><a:tc/></a:tr></a:tbl></p:sld>"#,
        );
        agrees_with_the_walk(
            r#"<p:sld xmlns:p="urn:p"><p:e xmlns:q="urn:q"/><p:f>xmlns text</p:f><p:g a="xmlns"/><p:h/></p:sld>"#,
        );
    }

    #[test]
    fn open_declaring_ancestors_and_redeclarations_are_walked() {
        agrees_with_the_walk(
            r#"<p:sld xmlns:p="urn:p"><p:frame xmlns:a="urn:a"><a:tbl><a:tr xmlns:a="urn:b"><a:tc/></a:tr><a:tr><a:tc/></a:tr></a:tbl></p:frame><p:after/></p:sld>"#,
        );
        agrees_with_the_walk(
            r#"<r xmlns:x="urn:a"><m xmlns:x="urn:b"><i xmlns:x="urn:a"><k/></i><j/></m><l/></r>"#,
        );
    }

    #[test]
    fn comments_cdata_and_instructions_are_walked() {
        agrees_with_the_walk(
            r#"<r xmlns:x="urn:a"><![CDATA[<b xmlns><!--]]><c xmlns:z="urn:z"> --><d/></c><e/></r>"#,
        );
        agrees_with_the_walk(
            r#"<r><!-- <f xmlns:y="urn:y"> --><g xmlns:y="urn:y"><h/></g><?pi <i xmlns:w="urn:w"?><j/></r>"#,
        );
    }
}
