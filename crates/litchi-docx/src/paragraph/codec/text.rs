#![expect(
    clippy::arbitrary_source_item_ordering,
    reason = "items remain grouped by OOXML schema family and package lifecycle"
)]
//! Streaming text extraction for paragraph and run content.

use crate::error::{Error, Result};
use crate::leniency::{TextDefect, ToleranceReport};
use litchi_core::{
    SequentialTextWriter, TextObjectKind, TextOutputError, TextOutputOptions, TextOutputReport,
};
use litchi_ooxml_common::private::{BindingTracker, split_qualified_name};
use litchi_ooxml_common::xml::decode_xml_reference;
use quick_xml::XmlVersion;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, QName, ResolveResult};
use quick_xml::reader::NsReader;
use quick_xml::reader::Reader;
use std::io::Write;

use super::super::model::Paragraph;
use super::symbol::{is_removed, run_symbol, symbol};
use super::xml::is_fragment_word_local_name;
#[cfg(test)]
use super::xml::is_fragment_word_name;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;

/// Maximum nesting depth accepted when extracting paragraph text.
const MAX_TEXT_SCAN_DEPTH: usize = 128;
/// Maximum number of elements scanned while extracting paragraph text.
const MAX_TEXT_SCAN_NODES: usize = 1_000_000;
/// Maximum raw text/reference bytes decoded in one borrowed chunk.
const MAX_TEXT_DECODE_CHUNK_BYTES: usize = 4096;
const MAX_TEXT_REFERENCE_BYTES: usize = 64 * 1024;

pub(crate) fn extract_word_text(xml_bytes: &[u8]) -> Result<String> {
    collect_word_text::<false, false>(xml_bytes, "", &[], false)
}

// Retained semantic owners know their root namespace. Only an unresolved
// root enables fragment fallback; an unqualified descendant cannot opt in.
// Raw fragment helpers retain their historical fallback policy.
pub(crate) fn extract_word_text_with_bindings(
    xml_bytes: &[u8],
    bindings: &[(Option<Vec<u8>>, Vec<u8>)],
) -> Result<String> {
    collect_word_text::<false, true>(xml_bytes, "", bindings, false)
}

/// [`extract_word_text_with_bindings`] of a run. The contents of a `removed`
/// run inside a tracked deletion or the source of a move are left out.
pub(super) fn extract_run_text(
    xml_bytes: &[u8],
    bindings: &[(Option<Vec<u8>>, Vec<u8>)],
    removed: bool,
) -> Result<String> {
    collect_word_text::<false, true>(xml_bytes, "", bindings, removed)
}

fn collect_word_text<const PARAGRAPHS: bool, const ROOT_ONLY: bool>(
    xml_bytes: &[u8],
    separator: &str,
    bindings: &[(Option<Vec<u8>>, Vec<u8>)],
    removed: bool,
) -> Result<String> {
    let mut result = String::new();
    scan_word_text::<PARAGRAPHS, ROOT_ONLY, _, _>(
        xml_bytes,
        separator,
        bindings,
        removed,
        |chunk| {
            result
                .try_reserve(chunk.len())
                .map_err(|source| Error::Allocation {
                    resource: "Word paragraph text",
                    source,
                })?;
            result.push_str(chunk);
            Ok::<(), Error>(())
        },
    )?;
    Ok(result)
}

/// Extract the visible text of a Word part with `separator` between its
/// paragraphs.
///
/// The text is [`extract_word_text`]'s, with `separator` written before every
/// paragraph after the first. A paragraph is a `w:p` that is not nested in
/// another `w:p`, as the paragraph range scanner counts them (a text box's
/// paragraphs stay part of the paragraph that anchors them), and an empty
/// `<w:p/>` is one too. For well-formed XML the result is therefore the
/// paragraph texts joined by `separator`; malformed XML fails exactly as
/// [`extract_word_text`] fails.
pub(crate) fn extract_word_paragraph_text(xml_bytes: &[u8], separator: &str) -> Result<String> {
    collect_word_text::<true, false>(xml_bytes, separator, &[], false)
}

/// Visible paragraphs in a fragment whose ancestors may bind more than
/// one prefix to the Word namespace.
pub(crate) fn extract_word_paragraph_text_with_bindings(
    xml_bytes: &[u8],
    separator: &str,
    bindings: &[(Option<Vec<u8>>, Vec<u8>)],
) -> Result<String> {
    collect_word_text::<true, true>(xml_bytes, separator, bindings, false)
}

pub(crate) fn for_each_word_text_chunk<F, E>(
    xml_bytes: &[u8],
    append: F,
) -> std::result::Result<(), E>
where
    F: FnMut(&str) -> std::result::Result<(), E>,
    E: From<Error>,
{
    scan_word_text::<false, false, F, E>(xml_bytes, "", &[], false, append)
}

/// The visible-text scanner behind [`for_each_word_text_chunk`] and
/// [`extract_word_paragraph_text`]. With `PARAGRAPHS` it also appends
/// `separator` before every paragraph after the first; without it, the
/// paragraph bookkeeping compiles away and `separator` is unused.
fn scan_word_text<const PARAGRAPHS: bool, const ROOT_ONLY: bool, F, E>(
    xml_bytes: &[u8],
    separator: &str,
    bindings: &[(Option<Vec<u8>>, Vec<u8>)],
    removed: bool,
    mut append: F,
) -> std::result::Result<(), E>
where
    F: FnMut(&str) -> std::result::Result<(), E>,
    E: From<Error>,
{
    // Plain reader + hand-rolled binding maintenance (as in litchi-odt): the
    // tracker replicates the push/pop `NsReader` performs inside
    // `read_resolved_event` (the `BindingTracker` byte-exactness contract).
    // Both the old slice-backed `NsReader` and this plain `Reader` borrow their
    // events; the removed work is namespace maintenance, not an event-buffer
    // copy. `NsReader::from_reader` is `Reader::from_reader` with default
    // configuration, so the tokenization and error stream are unchanged.
    //
    // Each element name is split once, at the same first colon `QName::prefix`
    // and `QName::local_name` split at, and resolved only where a verdict below
    // reads its namespace; resolution has no effect but its result.
    // `extract_word_text_base_oracle`, the production loop before the change
    // with quick-xml's own resolver, pins the output.
    let mut reader = Reader::from_reader(xml_bytes);
    // A retained cell has already been identified as a Word element.
    // Only inherited aliases for Word can contribute text. Avoid copying
    // the document's unrelated declarations into every cell, but still
    // process all declarations within the fragment, including rebinding.
    let inherited = bindings.iter().filter(|(_, uri)| {
        !PARAGRAPHS
            || !ROOT_ONLY
            || crate::namespace::is_wordprocessing_namespace(&ResolveResult::Bound(Namespace(uri)))
    });
    let mut tracker = BindingTracker::with_bindings(inherited.map(|(prefix, uri)| {
        (
            prefix.as_deref().map_or(
                quick_xml::name::PrefixDeclaration::Default,
                quick_xml::name::PrefixDeclaration::Named,
            ),
            uri.as_slice(),
        )
    }))
    .map_err(|error| E::from(Error::Xml(error.to_string())))?;
    let mut pending_pop = false;
    let mut saw_root = false;
    let mut fragment_prefix: Option<Option<Vec<u8>>> = None;
    let mut depth = 0usize;
    let mut nodes = 0usize;
    let mut text_depth = None;
    let mut tabs_depth = None;
    // Depth 0 lies outside the root, so nothing in the fragment ends it.
    let mut deleted_depth = removed.then_some(0);
    // The element depth of the open top-level `w:p` (0 when none is open,
    // since every element is at depth 1 or more), and whether a paragraph has
    // started; read only with `PARAGRAPHS`. Elements inside an open
    // paragraph, nested paragraphs included, need no paragraph check, and the
    // paragraph ends at the end tag that closes its depth.
    let mut paragraph_depth = 0usize;
    let mut paragraph_seen = false;

    loop {
        // The deferred pop of the previous `End`/`Empty` scope runs before
        // the read, exactly where `NsReader::read_event_impl` applies it.
        if pending_pop {
            tracker.pop();
            pending_pop = false;
        }
        let next = reader.read_event();
        let event = next
            .as_ref()
            .map_err(|error| E::from(Error::Xml(error.to_string())))?;
        match event {
            Event::Start(element) | Event::Empty(element) => {
                // As in NsReader, declarations take effect before resolving
                // this element. The end of an empty element pops on the next read.
                tracker
                    .push(element)
                    .map_err(|error| E::from(Error::Xml(error.to_string())))?;
                let empty = matches!(event, Event::Empty(_));
                pending_pop = empty;
                let (prefix, local) = split_qualified_name(element.name().into_inner());
                let paragraph = PARAGRAPHS && paragraph_depth == 0 && local == b"p";
                let character = word_control_character(local);
                let is_symbol = local == b"sym";
                let discover_prefix =
                    !empty && (!ROOT_ONLY || !saw_root) && fragment_prefix.is_none();
                let reads_word = paragraph
                    || ((character.is_some() || is_symbol) && tabs_depth.is_none())
                    || (!empty && (matches!(local, b"t" | b"tabs") || is_removed(local)));
                let is_word = if discover_prefix || reads_word {
                    let namespace = tracker.resolve_prefix_bytes(prefix);
                    if discover_prefix && !matches!(namespace, ResolveResult::Bound(_)) {
                        fragment_prefix = Some(
                            prefix
                                .map(|bytes| {
                                    checked_text_vec_clone(bytes, "Word text namespace prefix")
                                })
                                .transpose()
                                .map_err(E::from)?,
                        );
                    }
                    reads_word
                        && is_fragment_word_local_name(&namespace, local, local, &fragment_prefix)
                } else {
                    false
                };
                saw_root = true;
                nodes = nodes.checked_add(1).ok_or_else(|| {
                    E::from(Error::InvalidFormat(
                        "Word XML element counter overflow".to_string(),
                    ))
                })?;
                if nodes > MAX_TEXT_SCAN_NODES {
                    return Err(E::from(Error::InvalidFormat(format!(
                        "Word XML exceeds {MAX_TEXT_SCAN_NODES} elements"
                    ))));
                }
                if !empty {
                    depth = depth.checked_add(1).ok_or_else(|| {
                        E::from(Error::InvalidFormat(
                            "Word XML nesting is too deep".to_string(),
                        ))
                    })?;
                    if depth > MAX_TEXT_SCAN_DEPTH {
                        return Err(E::from(Error::InvalidFormat(format!(
                            "Word XML nesting exceeds the {MAX_TEXT_SCAN_DEPTH} depth limit"
                        ))));
                    }
                }
                if !is_word || deleted_depth.is_some() {
                    continue;
                }
                if paragraph {
                    if paragraph_seen {
                        append(separator)?;
                    }
                    paragraph_seen = true;
                    if !empty {
                        paragraph_depth = depth;
                    }
                }
                if !empty && local == b"tabs" {
                    tabs_depth = Some(depth);
                } else if !empty && is_removed(local) {
                    deleted_depth.get_or_insert(depth);
                } else if !empty && local == b"t" && text_depth.is_none() {
                    text_depth = Some(depth);
                } else if tabs_depth.is_none()
                    && let Some(character) = character.or_else(|| {
                        let shown = is_symbol.then_some(element)?;
                        symbol(shown, &|attr| {
                            let namespace = tracker.resolve_prefix_bytes(attr);
                            is_fragment_word_local_name(
                                &namespace,
                                b"char",
                                b"char",
                                &fragment_prefix,
                            )
                        })
                    })
                {
                    let mut encoded = [0_u8; 4];
                    append(character.encode_utf8(&mut encoded))?;
                }
            },
            Event::Text(text) if text_depth.is_some() => {
                // The reader delivers references as GeneralRef events.
                append_xml_text_chunks_without_entities(text.as_ref(), &mut append)?;
            },
            Event::CData(text) if text_depth.is_some() => {
                append_xml_text_chunks_without_entities(text.as_ref(), &mut append)?;
            },
            Event::GeneralRef(reference) => {
                let decoded = decode_word_xml_reference(reference).map_err(E::from)?;
                if text_depth.is_some() {
                    append_utf8_str_chunks(&decoded, &mut append)?;
                }
            },
            Event::End(_) => {
                pending_pop = true;
                if tabs_depth == Some(depth) {
                    tabs_depth = None;
                }
                if deleted_depth == Some(depth) {
                    deleted_depth = None;
                }
                // The reader checks end names. At this depth it is closing
                // exactly the text element that set text_depth.
                if text_depth == Some(depth) {
                    text_depth = None;
                }
                // The end tag at the open paragraph's depth closes it.
                if PARAGRAPHS && paragraph_depth == depth {
                    paragraph_depth = 0;
                }
                depth = depth.checked_sub(1).ok_or_else(|| {
                    E::from(Error::InvalidFormat("invalid Word XML nesting".to_string()))
                })?;
            },
            Event::Eof if depth != 0 || text_depth.is_some() => {
                return Err(E::from(Error::InvalidFormat(
                    "unterminated Word XML".to_string(),
                )));
            },
            Event::Eof => break,
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_) => {},
        }
    }
    Ok(())
}

fn checked_text_vec_clone(bytes: &[u8], resource: &'static str) -> Result<Vec<u8>> {
    let mut copy = Vec::new();
    copy.try_reserve_exact(bytes.len())
        .map_err(|source| Error::Allocation { resource, source })?;
    copy.extend_from_slice(bytes);
    Ok(copy)
}

fn is_supported_xml_reference(reference: &[u8]) -> bool {
    if reference == b"lt"
        || reference == b"gt"
        || reference == b"amp"
        || reference == b"apos"
        || reference == b"quot"
    {
        return true;
    }
    let (digits, hexadecimal) = if reference.first() == Some(&b'#') {
        if reference.get(1) == Some(&b'x') || reference.get(1) == Some(&b'X') {
            (reference.get(2..).unwrap_or_default(), true)
        } else {
            (reference.get(1..).unwrap_or_default(), false)
        }
    } else {
        return false;
    };
    !digits.is_empty()
        && digits.iter().all(|digit| {
            if hexadecimal {
                digit.is_ascii_hexdigit()
            } else {
                digit.is_ascii_digit()
            }
        })
}

fn decode_word_xml_reference(reference: &quick_xml::events::BytesRef<'_>) -> Result<String> {
    let reference_bytes = reference.as_ref();
    if reference_bytes.len() > MAX_TEXT_REFERENCE_BYTES {
        return Err(Error::InvalidFormat(format!(
            "Word XML reference exceeds the {MAX_TEXT_REFERENCE_BYTES}-byte limit"
        )));
    }
    if !is_supported_xml_reference(reference_bytes) {
        return Err(Error::InvalidFormat(
            "unsupported Word XML general entity reference".to_string(),
        ));
    }
    decode_xml_reference(reference).map_err(Error::from)
}

#[cfg(test)]
fn append_xml_text_chunks<F, E>(raw: &[u8], append: &mut F) -> std::result::Result<(), E>
where
    F: FnMut(&str) -> std::result::Result<(), E>,
    E: From<Error>,
{
    let mut cursor = 0usize;
    let mut plain_start = 0usize;
    while cursor < raw.len() {
        if raw[cursor] != b'&' {
            cursor += 1;
            continue;
        }
        append_xml_text_chunks_without_entities(&raw[plain_start..cursor], append)?;
        let entity_end = raw[cursor + 1..]
            .iter()
            .position(|byte| *byte == b';')
            .map(|relative| cursor + 1 + relative)
            .ok_or_else(|| {
                E::from(Error::InvalidFormat(
                    "unterminated Word XML text reference".to_string(),
                ))
            })?;
        let entity = &raw[cursor..=entity_end];
        if entity.len() > MAX_TEXT_REFERENCE_BYTES {
            return Err(E::from(Error::InvalidFormat(format!(
                "Word XML reference exceeds the {MAX_TEXT_REFERENCE_BYTES}-byte limit"
            ))));
        }
        let entity = std::str::from_utf8(entity).map_err(|_| {
            E::from(Error::InvalidFormat(
                "Word XML text reference is not valid UTF-8".to_string(),
            ))
        })?;
        let decoded = quick_xml::escape::unescape(entity)
            .map_err(|error| E::from(Error::Xml(error.to_string())))?;
        append_utf8_str_chunks(decoded.as_ref(), append)?;
        cursor = entity_end + 1;
        plain_start = cursor;
    }
    append_xml_text_chunks_without_entities(&raw[plain_start..], append)
}

fn append_xml_text_chunks_without_entities<F, E>(
    raw: &[u8],
    append: &mut F,
) -> std::result::Result<(), E>
where
    F: FnMut(&str) -> std::result::Result<(), E>,
    E: From<Error>,
{
    if !raw.contains(&b'\r') && !raw.contains(&b'\n') {
        return append_utf8_chunks(raw, append);
    }
    let mut cursor = 0usize;
    let mut plain_start = 0usize;
    while cursor < raw.len() {
        match raw[cursor] {
            b'\r' => {
                append_utf8_chunks(&raw[plain_start..cursor], append)?;
                append("\n")?;
                cursor += if raw.get(cursor + 1) == Some(&b'\n') {
                    2
                } else {
                    1
                };
                plain_start = cursor;
            },
            b'\n' => {
                append_utf8_chunks(&raw[plain_start..cursor], append)?;
                append("\n")?;
                cursor += 1;
                plain_start = cursor;
            },
            _ => cursor += 1,
        }
    }
    append_utf8_chunks(&raw[plain_start..], append)
}

fn append_utf8_chunks<F, E>(value: &[u8], append: &mut F) -> std::result::Result<(), E>
where
    F: FnMut(&str) -> std::result::Result<(), E>,
    E: From<Error>,
{
    let value = std::str::from_utf8(value).map_err(|_| {
        E::from(Error::InvalidFormat(
            "Word XML text is not valid UTF-8".to_string(),
        ))
    })?;
    append_utf8_str_chunks(value, append)
}

fn append_utf8_str_chunks<F, E>(value: &str, append: &mut F) -> std::result::Result<(), E>
where
    F: FnMut(&str) -> std::result::Result<(), E>,
    E: From<Error>,
{
    let mut cursor = 0usize;
    while cursor < value.len() {
        let mut end =
            value.len().min(
                cursor
                    .checked_add(MAX_TEXT_DECODE_CHUNK_BYTES)
                    .ok_or_else(|| {
                        E::from(Error::InvalidFormat(
                            "Word XML text chunk length overflow".to_string(),
                        ))
                    })?,
            );
        while end > cursor && !value.is_char_boundary(end) {
            end -= 1;
        }
        if end == cursor {
            return Err(E::from(Error::InvalidFormat(
                "Word XML text chunk is not valid UTF-8".to_string(),
            )));
        }
        append(&value[cursor..end])?;
        cursor = end;
    }
    Ok(())
}

// The sink path deliberately has its own bounded parser. The established
// `extract_word_text` projection is retained for compatibility and may return
// one caller-owned String for legacy APIs; this path must never accumulate a
// document-wide semantic String or paragraph collection.
pub(crate) const MAX_SEMANTIC_TEXT_RAW_XML_BYTES: usize = 64 * 1024 * 1024;
const MAX_SEMANTIC_TEXT_PROCESSED_XML_BYTES: usize = 64 * 1024 * 1024;
const MAX_SEMANTIC_TEXT_EVENTS: usize = 1_000_000;
const MAX_SEMANTIC_TEXT_DEPTH: usize = 128;
const MAX_SEMANTIC_TEXT_PARAGRAPHS: usize = 1_000_000;
const MAX_SEMANTIC_TEXT_RUNS: usize = 4_000_000;
const MAX_SEMANTIC_TEXT_EVENT_BYTES: usize = 1024 * 1024;
const MAX_SEMANTIC_TEXT_NAME_BYTES: usize = 64 * 1024;
const MAX_SEMANTIC_TEXT_REFERENCE_BYTES: usize = 64 * 1024;
const MAX_SEMANTIC_TEXT_ATTRIBUTE_BYTES: usize = 1024 * 1024;
const MAX_SEMANTIC_TEXT_NAMESPACE_BINDINGS: usize = 4096;
const MAX_SEMANTIC_TEXT_NAMESPACE_BYTES: usize = 4 * 1024 * 1024;
const MAX_SEMANTIC_TEXT_PARAGRAPH_BYTES: usize = 16 * 1024 * 1024;
const MAX_SEMANTIC_TEXT_DOCUMENT_BYTES: usize = 64 * 1024 * 1024;

pub(crate) const fn semantic_text_raw_xml_limit() -> usize {
    MAX_SEMANTIC_TEXT_RAW_XML_BYTES
}

pub(crate) fn write_text_to<W: Write + ?Sized>(
    xml_bytes: &[u8],
    output: &mut W,
    options: TextOutputOptions<'_>,
    tolerance: &mut ToleranceReport,
) -> std::result::Result<TextOutputReport, TextOutputError<Error>> {
    let mut writer = SequentialTextWriter::new(output, options);
    write_text_to_with_writer(xml_bytes, &mut writer, tolerance)?;
    Ok(writer.finish())
}

pub(crate) fn write_text_to_with_writer<'options, 'output, W: Write + ?Sized>(
    xml_bytes: &[u8],
    writer: &mut SequentialTextWriter<'options, 'output, W>,
    tolerance: &mut ToleranceReport,
) -> std::result::Result<(), TextOutputError<Error>> {
    write_text_to_with_operation_check(xml_bytes, writer, || Ok(()), tolerance)
}

pub(crate) fn write_text_to_with_operation_check<'options, 'output, W, F>(
    xml_bytes: &[u8],
    writer: &mut SequentialTextWriter<'options, 'output, W>,
    mut operation_check: F,
    tolerance: &mut ToleranceReport,
) -> std::result::Result<(), TextOutputError<Error>>
where
    W: Write + ?Sized,
    F: FnMut() -> Result<()>,
{
    if xml_bytes.len() > MAX_SEMANTIC_TEXT_RAW_XML_BYTES {
        return Err(writer.document_error(Error::InvalidFormat(format!(
            "semantic DOCX raw XML exceeds {MAX_SEMANTIC_TEXT_RAW_XML_BYTES} bytes"
        ))));
    }
    if xml_bytes.len() > MAX_SEMANTIC_TEXT_PROCESSED_XML_BYTES {
        return Err(writer.document_error(Error::InvalidFormat(format!(
            "semantic DOCX processed XML exceeds {MAX_SEMANTIC_TEXT_PROCESSED_XML_BYTES} bytes"
        ))));
    }

    operation_check().map_err(|error| writer.document_error(error))?;
    preflight_semantic_xml(xml_bytes, &mut operation_check)
        .map_err(|error| writer.document_error(error))?;
    operation_check().map_err(|error| writer.document_error(error))?;

    // The source is a byte slice, so the reader borrows its events from
    // `xml_bytes` (as the sibling `for_each_word_text_chunk` reads them).
    // `NsReader::<&[u8]>::read_event` and `read_event_into` are the same `read_event_impl` over the
    // same `ReaderState`, differing only in whether the token is handed back borrowed from the
    // input or copied into a caller buffer, so the event stream, the namespace push/pop and the
    // error stream are unchanged; the copy into `buffer` and the `into_owned()` copy out of it are
    // the only work removed. `preflight_semantic_xml` above has always read this same slice with
    // the borrowed form under the same configuration, so every document reaching this loop was
    // already tokenized that way once. Events borrow `xml_bytes`, not the reader, so the `&reader`
    // uses below are unaffected.
    let mut reader = NsReader::from_reader(xml_bytes);
    reader.config_mut().trim_text(false);
    reader.config_mut().check_end_names = true;
    let mut parser = SemanticTextParser::default();
    loop {
        operation_check().map_err(|error| writer.document_error(error))?;
        let event = reader
            .read_event()
            .map_err(|error| writer.document_error(Error::Xml(error.to_string())))?;
        operation_check().map_err(|error| writer.document_error(error))?;
        if let Event::Start(element) | Event::Empty(element) = &event {
            validate_semantic_attribute_names(&reader, element)
                .map_err(|error| writer.document_error(error))?;
        }
        let namespace = match &event {
            Event::Start(element) | Event::Empty(element) => {
                reader.resolver().resolve_element(element.name()).0
            },
            Event::End(element) => reader.resolver().resolve_element(element.name()).0,
            _ => ResolveResult::Unbound,
        };
        // Byte offset of the element's start tag within the visible part XML,
        // recorded as the defect context when the element is a foreign `*:t`.
        // `read_event` leaves `buffer_position` just past the tag, and
        // `BytesStart` borrows the tag with the angle brackets stripped (`<>`
        // for `Start`, `</>` for `Empty`), so the raw tag length is the
        // content length plus the bracket bytes.
        let element_offset = match &event {
            Event::Start(element) => reader
                .buffer_position()
                .saturating_sub(element.as_ref().len() as u64 + 2),
            Event::Empty(element) => reader
                .buffer_position()
                .saturating_sub(element.as_ref().len() as u64 + 3),
            _ => 0,
        };
        if parser
            .consume(
                namespace,
                event,
                writer,
                &mut operation_check,
                tolerance,
                element_offset,
            )
            .map_err(|error| match error {
                SemanticTextFailure::Document(source) => writer.document_error(source),
                SemanticTextFailure::Output(error) => error,
            })?
        {
            return Ok(());
        }
        operation_check().map_err(|error| writer.document_error(error))?;
    }
}

#[derive(Default)]
struct SemanticTextXmlBudget {
    events: usize,
    depth: usize,
    namespace_bindings: usize,
    namespace_bytes: usize,
}

impl SemanticTextXmlBudget {
    fn observe_event(&mut self, event: &Event<'_>) -> Result<()> {
        self.events = self.events.checked_add(1).ok_or_else(|| {
            Error::InvalidFormat("semantic DOCX XML event counter overflow".into())
        })?;
        if self.events > MAX_SEMANTIC_TEXT_EVENTS {
            return Err(Error::InvalidFormat(format!(
                "semantic DOCX XML exceeds {MAX_SEMANTIC_TEXT_EVENTS} events"
            )));
        }
        let bytes = semantic_event_bytes(event);
        if bytes > MAX_SEMANTIC_TEXT_EVENT_BYTES {
            return Err(Error::InvalidFormat(format!(
                "semantic DOCX XML event exceeds {MAX_SEMANTIC_TEXT_EVENT_BYTES} bytes"
            )));
        }
        Ok(())
    }

    fn observe_namespaces(&mut self, element: &quick_xml::events::BytesStart<'_>) -> Result<()> {
        if element.name().as_ref().len() > MAX_SEMANTIC_TEXT_NAME_BYTES {
            return Err(Error::InvalidFormat(format!(
                "semantic DOCX XML element name exceeds {MAX_SEMANTIC_TEXT_NAME_BYTES} bytes"
            )));
        }
        let mut attribute_bytes = 0usize;
        for attribute in element.checked_attributes() {
            let attribute = attribute.map_err(|error| Error::Xml(error.to_string()))?;
            let key = attribute.key.as_ref();
            attribute_bytes = attribute_bytes
                .checked_add(key.len())
                .and_then(|value| value.checked_add(attribute.value.len()))
                .ok_or_else(|| {
                    Error::InvalidFormat("semantic DOCX attribute length overflow".into())
                })?;
            if attribute_bytes > MAX_SEMANTIC_TEXT_ATTRIBUTE_BYTES {
                return Err(Error::InvalidFormat(format!(
                    "semantic DOCX XML exceeds {MAX_SEMANTIC_TEXT_ATTRIBUTE_BYTES} attribute bytes"
                )));
            }
            if key == b"xmlns" || key.starts_with(b"xmlns:") {
                self.namespace_bindings =
                    self.namespace_bindings.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat("semantic DOCX namespace counter overflow".into())
                    })?;
                self.namespace_bytes = self
                    .namespace_bytes
                    .checked_add(key.len())
                    .and_then(|value| value.checked_add(attribute.value.len()))
                    .ok_or_else(|| {
                        Error::InvalidFormat("semantic DOCX namespace byte counter overflow".into())
                    })?;
                if self.namespace_bindings > MAX_SEMANTIC_TEXT_NAMESPACE_BINDINGS {
                    return Err(Error::InvalidFormat(format!(
                        "semantic DOCX XML exceeds {MAX_SEMANTIC_TEXT_NAMESPACE_BINDINGS} namespace bindings"
                    )));
                }
                if self.namespace_bytes > MAX_SEMANTIC_TEXT_NAMESPACE_BYTES {
                    return Err(Error::InvalidFormat(format!(
                        "semantic DOCX XML exceeds {MAX_SEMANTIC_TEXT_NAMESPACE_BYTES} namespace bytes"
                    )));
                }
            }
        }
        Ok(())
    }

    fn start(&mut self) -> Result<()> {
        self.depth = self.depth.checked_add(1).ok_or_else(|| {
            Error::InvalidFormat("semantic DOCX XML depth counter overflow".into())
        })?;
        if self.depth > MAX_SEMANTIC_TEXT_DEPTH {
            return Err(Error::InvalidFormat(format!(
                "semantic DOCX XML exceeds {MAX_SEMANTIC_TEXT_DEPTH} depth"
            )));
        }
        Ok(())
    }

    fn end(&mut self) -> Result<()> {
        self.depth = self.depth.checked_sub(1).ok_or_else(|| {
            Error::InvalidFormat("semantic DOCX XML has an unexpected closing element".into())
        })?;
        Ok(())
    }
}

/// Where [`preflight_semantic_xml`] is relative to the single root element.
///
/// ```text
/// Prolog --start tag--> Open
/// Prolog --empty element--> Closed
/// Open   --root end tag--> Closed
/// Open | Closed --another top-level element--> refused
/// any    --text, character data, comment, declaration, DOCTYPE,
///          processing instruction or reference--> unchanged (accepted)
/// end of input--> refused in Prolog, or while an element is open
/// ```
#[derive(Clone, Copy, PartialEq, Eq)]
enum PreflightRootPhase {
    /// No root element has started.
    Prolog,
    /// Inside the root element.
    Open,
    /// The root element has ended.
    Closed,
}

fn preflight_semantic_xml<F>(xml_bytes: &[u8], operation_check: &mut F) -> Result<()>
where
    F: FnMut() -> Result<()>,
{
    let mut reader = Reader::from_reader(xml_bytes);
    reader.config_mut().trim_text(false);
    reader.config_mut().check_end_names = true;
    let mut budget = SemanticTextXmlBudget::default();
    let mut root_phase = PreflightRootPhase::Prolog;

    loop {
        operation_check()?;
        let event = reader
            .read_event()
            .map_err(|error| Error::Xml(error.to_string()))?;
        operation_check()?;
        budget.observe_event(&event)?;
        match event {
            Event::Start(element) => {
                if budget.depth == 0 {
                    if root_phase != PreflightRootPhase::Prolog {
                        return Err(Error::InvalidFormat(
                            "semantic DOCX XML has multiple roots".into(),
                        ));
                    }
                    root_phase = PreflightRootPhase::Open;
                }
                budget.observe_namespaces(&element)?;
                budget.start()?;
            },
            Event::Empty(element) => {
                if budget.depth == 0 {
                    if root_phase != PreflightRootPhase::Prolog {
                        return Err(Error::InvalidFormat(
                            "semantic DOCX XML has multiple roots".into(),
                        ));
                    }
                    root_phase = PreflightRootPhase::Closed;
                }
                let empty_depth = budget.depth.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("semantic DOCX XML depth counter overflow".into())
                })?;
                if empty_depth > MAX_SEMANTIC_TEXT_DEPTH {
                    return Err(Error::InvalidFormat(format!(
                        "semantic DOCX XML exceeds {MAX_SEMANTIC_TEXT_DEPTH} depth"
                    )));
                }
                budget.observe_namespaces(&element)?;
            },
            Event::End(element) => {
                if element.name().as_ref().len() > MAX_SEMANTIC_TEXT_NAME_BYTES {
                    return Err(Error::InvalidFormat(format!(
                        "semantic DOCX XML end name exceeds {MAX_SEMANTIC_TEXT_NAME_BYTES} bytes"
                    )));
                }
                budget.end()?;
                if budget.depth == 0 {
                    root_phase = PreflightRootPhase::Closed;
                }
            },
            Event::GeneralRef(reference) => {
                if reference.as_ref().len() > MAX_SEMANTIC_TEXT_REFERENCE_BYTES {
                    return Err(Error::InvalidFormat(format!(
                        "semantic DOCX XML reference exceeds {MAX_SEMANTIC_TEXT_REFERENCE_BYTES} bytes"
                    )));
                }
            },
            Event::Eof => {
                match root_phase {
                    PreflightRootPhase::Prolog => {
                        return Err(Error::InvalidFormat(
                            "semantic DOCX XML lacks an element root".into(),
                        ));
                    },
                    PreflightRootPhase::Open | PreflightRootPhase::Closed => {},
                }
                if budget.depth != 0 {
                    return Err(Error::InvalidFormat(
                        "semantic DOCX XML has unbalanced elements".into(),
                    ));
                }
                return Ok(());
            },
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_) => {},
        }
    }
}

fn semantic_event_bytes(event: &Event<'_>) -> usize {
    match event {
        Event::Start(element) => element.as_ref().len(),
        Event::Empty(element) => element.as_ref().len(),
        Event::End(element) => element.as_ref().len(),
        Event::Text(text) => text.as_ref().len(),
        Event::CData(text) => text.as_ref().len(),
        Event::Comment(comment) => comment.as_ref().len(),
        Event::DocType(doctype) => doctype.as_ref().len(),
        Event::PI(pi) => pi.as_ref().len(),
        Event::Decl(decl) => decl.as_ref().len(),
        Event::GeneralRef(reference) => reference.as_ref().len(),
        Event::Eof => 0,
    }
}

fn validate_semantic_attributes(element: &quick_xml::events::BytesStart<'_>) -> Result<()> {
    let mut total = 0usize;
    for attribute in element.checked_attributes() {
        let attribute = attribute.map_err(|error| Error::Xml(error.to_string()))?;
        total = total
            .checked_add(attribute.key.as_ref().len())
            .and_then(|value| value.checked_add(attribute.value.len()))
            .ok_or_else(|| {
                Error::InvalidFormat("semantic DOCX attribute length overflow".into())
            })?;
        if total > MAX_SEMANTIC_TEXT_ATTRIBUTE_BYTES {
            return Err(Error::InvalidFormat(format!(
                "semantic DOCX XML exceeds {MAX_SEMANTIC_TEXT_ATTRIBUTE_BYTES} attribute bytes"
            )));
        }
        let value = attribute
            .normalized_value(XmlVersion::Implicit1_0)
            .map_err(|error| Error::Xml(error.to_string()))?;
        validate_xml_characters(&value)?;
    }
    Ok(())
}

fn validate_semantic_attribute_names(
    reader: &NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
) -> Result<()> {
    for attribute in element.checked_attributes() {
        let attribute = attribute.map_err(|error| Error::Xml(error.to_string()))?;
        let name = attribute.key.as_ref();
        if name == b"xmlns" || name.starts_with(b"xmlns:") {
            continue;
        }
        if let ResolveResult::Unknown(prefix) = reader.resolver().resolve_attribute(attribute.key).0
        {
            return Err(Error::InvalidFormat(format!(
                "unresolved semantic DOCX attribute namespace prefix '{}'",
                String::from_utf8_lossy(prefix.as_ref())
            )));
        }
    }
    Ok(())
}

fn validate_semantic_element_namespace(namespace: &ResolveResult<'_>) -> Result<()> {
    if let ResolveResult::Unknown(prefix) = namespace {
        return Err(Error::InvalidFormat(format!(
            "unresolved semantic DOCX element namespace prefix '{}'",
            String::from_utf8_lossy(prefix.as_ref())
        )));
    }
    Ok(())
}

fn is_word_element(namespace: &ResolveResult<'_>, name: QName<'_>, local_name: &[u8]) -> bool {
    name.local_name().as_ref() == local_name
        && matches!(
            namespace,
            ResolveResult::Bound(Namespace(value))
                if *value == crate::namespace::WORDPROCESSINGML_NAMESPACE
                    || *value == crate::namespace::STRICT_WORDPROCESSINGML_NAMESPACE
        )
}

fn is_word_text_name(namespace: &ResolveResult<'_>, name: QName<'_>) -> bool {
    is_word_element(namespace, name, b"t")
}

fn is_word_control_name(namespace: &ResolveResult<'_>, name: QName<'_>) -> bool {
    is_word_element(namespace, name, b"tab")
        || is_word_element(namespace, name, b"br")
        || is_word_element(namespace, name, b"cr")
        || is_word_element(namespace, name, b"noBreakHyphen")
        || is_word_element(namespace, name, b"softHyphen")
}

fn validate_xml_characters(value: &str) -> Result<()> {
    if litchi_core::xml::is_xml_text(value) {
        Ok(())
    } else {
        Err(Error::InvalidFormat(
            "semantic DOCX XML contains an invalid XML character".into(),
        ))
    }
}

fn validate_xml_comment(comment: &str) -> Result<()> {
    validate_xml_characters(comment)?;
    if comment.contains("--") || comment.ends_with('-') {
        return Err(Error::InvalidFormat(
            "semantic DOCX XML contains an invalid comment".into(),
        ));
    }
    Ok(())
}

enum SemanticTextFailure {
    Document(Error),
    Output(TextOutputError<Error>),
}

#[derive(Default)]
struct SemanticTextParser {
    budget: SemanticTextXmlBudget,
    root_seen: bool,
    declaration_seen: bool,
    document_event_seen: bool,
    paragraph_depth: Option<usize>,
    // A Word text box can contain several paragraphs, including table cells.
    // Their text belongs to the anchor, but none can itself contain a paragraph.
    text_box_depth: Option<usize>,
    text_box_paragraph_depth: Option<usize>,
    tabs_depth: Option<usize>,
    /// Depth of the outermost open `w:del` or `w:moveFrom`.
    deleted_depth: Option<usize>,
    text_depth: Option<usize>,
    /// Depth of the outermost open foreign `*:t` element (OMML `m:t`,
    /// DrawingML `a:t`). While set, the subtree is opaque: its events are
    /// still budgeted and checked for well-formedness, but contribute no text
    /// and no WordprocessingML structure.
    foreign_text_depth: Option<usize>,
    paragraph: Option<String>,
    // Keep one bounded allocation across paragraphs. The parser still checks
    // each paragraph against MAX_SEMANTIC_TEXT_PARAGRAPH_BYTES before every
    // reserve and append; this only retains the largest paragraph capacity
    // until the current write operation finishes.
    paragraph_buffer: String,
    paragraphs: usize,
    runs: usize,
    decoded_document_bytes: usize,
}

impl SemanticTextParser {
    fn increment(value: &mut usize, limit: usize, resource: &'static str) -> Result<()> {
        *value = value
            .checked_add(1)
            .ok_or_else(|| Error::InvalidFormat(format!("{resource} counter overflow")))?;
        if *value > limit {
            return Err(Error::InvalidFormat(format!("{resource} exceeds {limit}")));
        }
        Ok(())
    }

    fn append(&mut self, value: &str) -> Result<()> {
        if value.is_empty() || self.deleted_depth.is_some() {
            return Ok(());
        }
        let paragraph = self.paragraph.as_mut().ok_or_else(|| {
            Error::InvalidFormat("semantic DOCX text appears outside a paragraph".into())
        })?;
        let paragraph_bytes = paragraph.len().checked_add(value.len()).ok_or_else(|| {
            Error::InvalidFormat("semantic DOCX paragraph length overflow".into())
        })?;
        if paragraph_bytes > MAX_SEMANTIC_TEXT_PARAGRAPH_BYTES {
            return Err(Error::InvalidFormat(format!(
                "semantic DOCX paragraph text exceeds {MAX_SEMANTIC_TEXT_PARAGRAPH_BYTES} bytes"
            )));
        }
        let document_bytes = self
            .decoded_document_bytes
            .checked_add(value.len())
            .ok_or_else(|| Error::InvalidFormat("semantic DOCX decoded length overflow".into()))?;
        if document_bytes > MAX_SEMANTIC_TEXT_DOCUMENT_BYTES {
            return Err(Error::InvalidFormat(format!(
                "semantic DOCX decoded text exceeds {MAX_SEMANTIC_TEXT_DOCUMENT_BYTES} bytes"
            )));
        }
        paragraph
            .try_reserve(value.len())
            .map_err(|source| Error::Allocation {
                resource: "semantic DOCX current paragraph text",
                source,
            })?;
        paragraph.push_str(value);
        self.decoded_document_bytes = document_bytes;
        Ok(())
    }

    fn append_control(&mut self, character: char) -> Result<()> {
        let mut encoded = [0_u8; 4];
        self.append(character.encode_utf8(&mut encoded))
    }

    fn observe_paragraph(&mut self) -> Result<()> {
        if self.paragraph_depth.is_some()
            && (self.text_box_depth.is_none() || self.text_box_paragraph_depth.is_some())
        {
            return Err(Error::InvalidFormat(
                "nested semantic DOCX paragraphs are not supported".into(),
            ));
        }
        Self::increment(
            &mut self.paragraphs,
            MAX_SEMANTIC_TEXT_PARAGRAPHS,
            "semantic DOCX paragraphs",
        )
    }

    fn start_element(
        &mut self,
        namespace: &ResolveResult<'_>,
        element: &quick_xml::events::BytesStart<'_>,
        tolerance: &mut ToleranceReport,
        element_offset: u64,
    ) -> Result<()> {
        validate_semantic_attributes(element)?;
        let name = element.name();
        if is_word_element(namespace, name, b"tabs") {
            self.tabs_depth = Some(self.budget.depth);
        }
        if self.deleted_depth.is_none()
            && (is_word_element(namespace, name, b"del")
                || is_word_element(namespace, name, b"moveFrom"))
        {
            self.deleted_depth = Some(self.budget.depth);
        }
        if self.tabs_depth.is_none()
            && is_word_control_name(namespace, name)
            && self.paragraph.is_none()
        {
            return Err(Error::InvalidFormat(
                "semantic DOCX control appears outside a paragraph".into(),
            ));
        }
        if is_word_element(namespace, name, b"p") {
            self.observe_paragraph()?;
            if self.paragraph_depth.is_some() {
                self.text_box_paragraph_depth = Some(self.budget.depth);
            } else {
                self.paragraph_depth = Some(self.budget.depth);
                let mut paragraph = std::mem::take(&mut self.paragraph_buffer);
                paragraph.clear();
                self.paragraph = Some(paragraph);
            }
        } else if is_word_element(namespace, name, b"r") {
            Self::increment(&mut self.runs, MAX_SEMANTIC_TEXT_RUNS, "semantic DOCX runs")?;
        } else if is_word_element(namespace, name, b"txbxContent")
            && self.paragraph_depth.is_some()
            && self.text_box_depth.is_none()
        {
            self.text_box_depth = Some(self.budget.depth);
        }
        if self.text_depth.is_some() {
            return Err(Error::InvalidFormat(
                "nested semantic DOCX elements inside w:t are not permitted".into(),
            ));
        }
        if name.local_name().as_ref() == b"t" && !is_word_text_name(namespace, name) {
            // A text-bearing element bound to a namespace other than
            // WordprocessingML (OMML `m:t` inside `m:oMath`, DrawingML `a:t`
            // in an inline shape). Word, LibreOffice, and this crate's
            // `extract_word_text` scanner all treat the subtree as opaque: it
            // contributes no text (capture opens only on `w:t`) and the walk
            // resumes after its end tag. Apply that Word-compatible repair and
            // record it instead of failing the whole extraction.
            tolerance.record(TextDefect::SkippedForeignMarkup, element_offset);
            self.foreign_text_depth = Some(self.budget.depth);
            return Ok(());
        }
        if self.tabs_depth.is_none()
            && self.deleted_depth.is_none()
            && self.paragraph.is_some()
            && is_word_element(namespace, name, b"sym")
            && let Some(c) = run_symbol(element)
        {
            self.append_control(c)?;
        }
        if self.tabs_depth.is_none() && is_word_control_name(namespace, name) {
            let character = if is_word_element(namespace, name, b"tab") {
                '\t'
            } else if is_word_element(namespace, name, b"noBreakHyphen") {
                '\u{2011}'
            } else if is_word_element(namespace, name, b"softHyphen") {
                '\u{00ad}'
            } else {
                '\n'
            };
            self.append_control(character)?;
        }
        Ok(())
    }

    fn empty_element<W: Write + ?Sized, F: FnMut() -> Result<()>>(
        &mut self,
        namespace: &ResolveResult<'_>,
        element: &quick_xml::events::BytesStart<'_>,
        writer: &mut SequentialTextWriter<'_, '_, W>,
        operation_check: &mut F,
        tolerance: &mut ToleranceReport,
        element_offset: u64,
    ) -> std::result::Result<(), SemanticTextFailure> {
        validate_semantic_attributes(element).map_err(SemanticTextFailure::Document)?;
        let name = element.name();
        if self.text_depth.is_some() {
            return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                "nested semantic DOCX elements inside w:t are not permitted".into(),
            )));
        }
        if name.local_name().as_ref() == b"t" && !is_word_text_name(namespace, name) {
            // The `Start` repair above, for an empty foreign `*:t`: opaque,
            // no text, recorded.
            tolerance.record(TextDefect::SkippedForeignMarkup, element_offset);
            return Ok(());
        }
        if is_word_element(namespace, name, b"p") {
            self.observe_paragraph()
                .map_err(SemanticTextFailure::Document)?;
            if self.paragraph_depth.is_some() {
                return Ok(());
            }
            operation_check().map_err(SemanticTextFailure::Document)?;
            writer
                .write_object::<Error>(TextObjectKind::Paragraph, "")
                .map_err(SemanticTextFailure::Output)?;
        } else if is_word_element(namespace, name, b"r") {
            Self::increment(&mut self.runs, MAX_SEMANTIC_TEXT_RUNS, "semantic DOCX runs")
                .map_err(SemanticTextFailure::Document)?;
        } else if is_word_text_name(namespace, name) {
            if self.paragraph_depth.is_none() {
                return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                    "semantic DOCX w:t appears outside a paragraph".into(),
                )));
            }
        } else if self.tabs_depth.is_none()
            && self.deleted_depth.is_none()
            && self.paragraph.is_some()
            && is_word_element(namespace, name, b"sym")
            && let Some(c) = run_symbol(element)
        {
            self.append_control(c)
                .map_err(SemanticTextFailure::Document)?;
        } else if self.tabs_depth.is_none() && is_word_control_name(namespace, name) {
            if self.paragraph.is_none() {
                return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                    "semantic DOCX control appears outside a paragraph".into(),
                )));
            }
            let character = if is_word_element(namespace, name, b"tab") {
                '\t'
            } else if is_word_element(namespace, name, b"noBreakHyphen") {
                '\u{2011}'
            } else if is_word_element(namespace, name, b"softHyphen") {
                '\u{00ad}'
            } else {
                '\n'
            };
            self.append_control(character)
                .map_err(SemanticTextFailure::Document)?;
        }
        Ok(())
    }

    fn end_element<W: Write + ?Sized, F: FnMut() -> Result<()>>(
        &mut self,
        namespace: &ResolveResult<'_>,
        element: &quick_xml::events::BytesEnd<'_>,
        writer: &mut SequentialTextWriter<'_, '_, W>,
        operation_check: &mut F,
    ) -> std::result::Result<(), SemanticTextFailure> {
        validate_semantic_element_namespace(namespace).map_err(SemanticTextFailure::Document)?;
        let name = element.name();
        if self.tabs_depth == Some(self.budget.depth) {
            self.tabs_depth = None;
        }
        if self.deleted_depth == Some(self.budget.depth) {
            self.deleted_depth = None;
        }
        if self.text_box_depth == Some(self.budget.depth) {
            self.text_box_depth = None;
        }
        // Inside an opaque foreign `*:t` subtree nothing needs a verdict: its
        // start tag was already recorded once as
        // `TextDefect::SkippedForeignMarkup`, and the reader's end-name check
        // guarantees the tags balance. The subtree closes with its own end tag.
        if let Some(foreign_depth) = self.foreign_text_depth {
            if foreign_depth == self.budget.depth {
                self.foreign_text_depth = None;
            }
            return Ok(());
        }
        if is_word_text_name(namespace, name) {
            if self.text_depth != Some(self.budget.depth) {
                return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                    "unbalanced semantic DOCX w:t".into(),
                )));
            }
            self.text_depth = None;
        }
        if is_word_element(namespace, name, b"p") {
            if self.text_box_paragraph_depth == Some(self.budget.depth) {
                self.text_box_paragraph_depth = None;
                return Ok(());
            }
            if self.paragraph_depth != Some(self.budget.depth) {
                return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                    "unbalanced semantic DOCX paragraph".into(),
                )));
            }
            let paragraph = self.paragraph.take().ok_or_else(|| {
                SemanticTextFailure::Document(Error::InvalidFormat(
                    "semantic DOCX paragraph state is missing".into(),
                ))
            })?;
            self.paragraph_depth = None;
            operation_check().map_err(SemanticTextFailure::Document)?;
            writer
                .write_object::<Error>(TextObjectKind::Paragraph, &paragraph)
                .map_err(SemanticTextFailure::Output)?;
            self.paragraph_buffer = paragraph;
        }
        Ok(())
    }

    fn text_event(&mut self, text: &quick_xml::events::BytesText<'_>) -> Result<()> {
        let decoded = text
            .xml_content(XmlVersion::Explicit1_0)
            .map_err(|error| Error::Xml(error.to_string()))?;
        let decoded =
            quick_xml::escape::unescape(&decoded).map_err(|error| Error::Xml(error.to_string()))?;
        validate_xml_characters(&decoded)?;
        if decoded.len() > MAX_SEMANTIC_TEXT_EVENT_BYTES {
            return Err(Error::InvalidFormat(format!(
                "semantic DOCX decoded text event exceeds {MAX_SEMANTIC_TEXT_EVENT_BYTES} bytes"
            )));
        }
        self.append(&decoded)
    }

    fn cdata_event(&mut self, text: &quick_xml::events::BytesCData<'_>) -> Result<()> {
        let decoded = Self::decode_cdata(text)?;
        self.append(&decoded)
    }

    fn decode_cdata<'text>(
        text: &'text quick_xml::events::BytesCData<'_>,
    ) -> Result<std::borrow::Cow<'text, str>> {
        let decoded = text
            .xml_content(XmlVersion::Explicit1_0)
            .map_err(|error| Error::Xml(error.to_string()))?;
        validate_xml_characters(&decoded)?;
        if decoded.len() > MAX_SEMANTIC_TEXT_EVENT_BYTES {
            return Err(Error::InvalidFormat(format!(
                "semantic DOCX decoded CDATA event exceeds {MAX_SEMANTIC_TEXT_EVENT_BYTES} bytes"
            )));
        }
        Ok(decoded)
    }

    fn reference_event(&mut self, reference: &quick_xml::events::BytesRef<'_>) -> Result<()> {
        let decoded = Self::decode_reference(reference)?;
        self.append(&decoded)
    }

    fn decode_reference(reference: &quick_xml::events::BytesRef<'_>) -> Result<String> {
        if reference.as_ref().len() > MAX_SEMANTIC_TEXT_REFERENCE_BYTES {
            return Err(Error::InvalidFormat(format!(
                "semantic DOCX XML reference exceeds {MAX_SEMANTIC_TEXT_REFERENCE_BYTES} bytes"
            )));
        }
        let decoded = decode_xml_reference(reference)?;
        validate_xml_characters(&decoded)?;
        if decoded.len() > MAX_SEMANTIC_TEXT_EVENT_BYTES {
            return Err(Error::InvalidFormat(format!(
                "semantic DOCX decoded reference exceeds {MAX_SEMANTIC_TEXT_EVENT_BYTES} bytes"
            )));
        }
        Ok(decoded)
    }

    fn consume<W: Write + ?Sized, F: FnMut() -> Result<()>>(
        &mut self,
        namespace: ResolveResult<'_>,
        event: Event<'_>,
        writer: &mut SequentialTextWriter<'_, '_, W>,
        operation_check: &mut F,
        tolerance: &mut ToleranceReport,
        element_offset: u64,
    ) -> std::result::Result<bool, SemanticTextFailure> {
        self.budget
            .observe_event(&event)
            .map_err(SemanticTextFailure::Document)?;
        let declaration_is_first = !self.document_event_seen;
        if !matches!(event, Event::Eof) {
            self.document_event_seen = true;
        }
        match event {
            Event::Start(element) => {
                validate_semantic_element_namespace(&namespace)
                    .map_err(SemanticTextFailure::Document)?;
                if self.budget.depth == 0 {
                    if self.root_seen || !is_word_element(&namespace, element.name(), b"document") {
                        return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                            "semantic DOCX XML has an invalid root".into(),
                        )));
                    }
                    self.root_seen = true;
                }
                self.budget
                    .observe_namespaces(&element)
                    .map_err(SemanticTextFailure::Document)?;
                self.budget.start().map_err(SemanticTextFailure::Document)?;
                if self.foreign_text_depth.is_some() {
                    // Opaque foreign `*:t` subtree: checked, never interpreted.
                    validate_semantic_attributes(&element)
                        .map_err(SemanticTextFailure::Document)?;
                    return Ok(false);
                }
                self.start_element(&namespace, &element, tolerance, element_offset)
                    .map_err(SemanticTextFailure::Document)?;
                if is_word_text_name(&namespace, element.name()) {
                    if self.paragraph_depth.is_none() {
                        return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                            "semantic DOCX w:t appears outside a paragraph".into(),
                        )));
                    }
                    self.text_depth = Some(self.budget.depth);
                }
            },
            Event::Empty(element) => {
                validate_semantic_element_namespace(&namespace)
                    .map_err(SemanticTextFailure::Document)?;
                if self.budget.depth == 0 {
                    if self.root_seen || !is_word_element(&namespace, element.name(), b"document") {
                        return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                            "semantic DOCX XML has an invalid root".into(),
                        )));
                    }
                    self.root_seen = true;
                }
                self.budget
                    .observe_namespaces(&element)
                    .map_err(SemanticTextFailure::Document)?;
                if self.foreign_text_depth.is_some() {
                    // Opaque foreign `*:t` subtree: checked, never interpreted.
                    validate_semantic_attributes(&element)
                        .map_err(SemanticTextFailure::Document)?;
                    return Ok(false);
                }
                self.empty_element(
                    &namespace,
                    &element,
                    writer,
                    operation_check,
                    tolerance,
                    element_offset,
                )?;
            },
            Event::End(element) => {
                self.end_element(&namespace, &element, writer, operation_check)?;
                self.budget.end().map_err(SemanticTextFailure::Document)?;
            },
            Event::Text(text) if self.text_depth.is_some() => {
                self.text_event(&text)
                    .map_err(SemanticTextFailure::Document)?;
            },
            Event::Text(text) => {
                let decoded = text.xml_content(XmlVersion::Explicit1_0).map_err(|error| {
                    SemanticTextFailure::Document(Error::Xml(error.to_string()))
                })?;
                let decoded = quick_xml::escape::unescape(&decoded).map_err(|error| {
                    SemanticTextFailure::Document(Error::Xml(error.to_string()))
                })?;
                validate_xml_characters(&decoded).map_err(SemanticTextFailure::Document)?;
                if decoded.len() > MAX_SEMANTIC_TEXT_EVENT_BYTES {
                    return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                        "semantic DOCX decoded text event is too large".into(),
                    )));
                }
                if self.budget.depth == 0 && !decoded.as_bytes().iter().all(u8::is_ascii_whitespace)
                {
                    return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                        "semantic DOCX XML has text outside its root".into(),
                    )));
                }
            },
            Event::CData(text) if self.text_depth.is_some() => {
                self.cdata_event(&text)
                    .map_err(SemanticTextFailure::Document)?;
            },
            Event::CData(text) if self.foreign_text_depth.is_some() => {
                // Opaque foreign text: validated like any CDATA, never emitted.
                Self::decode_cdata(&text).map_err(SemanticTextFailure::Document)?;
            },
            Event::CData(_) if self.budget.depth == 0 => {
                return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                    "semantic DOCX XML has CDATA outside its root".into(),
                )));
            },
            Event::CData(text) => {
                // Character data outside `w:t` (for example in
                // `w:instrText`) is conformant XML and contributes no text,
                // exactly like the equivalent plain text event above: it is
                // decoded and validated, never emitted. Nothing is repaired,
                // so nothing is recorded.
                Self::decode_cdata(&text).map_err(SemanticTextFailure::Document)?;
            },
            Event::GeneralRef(reference) if self.text_depth.is_some() => {
                self.reference_event(&reference)
                    .map_err(SemanticTextFailure::Document)?;
            },
            Event::GeneralRef(reference) if self.foreign_text_depth.is_some() => {
                // Opaque foreign text (`<m:t>a&lt;b</m:t>`): the reference is
                // decoded and checked like any other, never emitted.
                Self::decode_reference(&reference).map_err(SemanticTextFailure::Document)?;
            },
            Event::GeneralRef(_) if self.budget.depth == 0 => {
                return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                    "semantic DOCX XML has a reference outside its root".into(),
                )));
            },
            Event::GeneralRef(reference) => {
                // A reference outside `w:t` (`&quot;` in a field instruction)
                // is ordinary escaped text that this sink does not emit. It is
                // decoded and checked like any other — an undeclared entity
                // stays fatal — and otherwise treated like its literal text.
                Self::decode_reference(&reference).map_err(SemanticTextFailure::Document)?;
            },
            Event::Decl(_) => {
                if self.declaration_seen || !declaration_is_first || self.root_seen {
                    return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                        "XML declarations must be the first DOCX document event".into(),
                    )));
                }
                self.declaration_seen = true;
            },
            Event::DocType(_) => {
                return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                    "DTD declarations are not permitted in semantic DOCX text".into(),
                )));
            },
            Event::PI(_) => {
                return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                    "processing instructions are not permitted in semantic DOCX text".into(),
                )));
            },
            Event::Comment(comment) => {
                let decoded = comment.decode().map_err(|error| {
                    SemanticTextFailure::Document(Error::Xml(error.to_string()))
                })?;
                validate_xml_comment(&decoded).map_err(SemanticTextFailure::Document)?;
            },
            Event::Eof => {
                if !self.root_seen {
                    return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                        "semantic DOCX XML lacks an element root".into(),
                    )));
                }
                if self.budget.depth != 0
                    || self.paragraph_depth.is_some()
                    || self.text_depth.is_some()
                    || self.foreign_text_depth.is_some()
                {
                    return Err(SemanticTextFailure::Document(Error::InvalidFormat(
                        "semantic DOCX XML has unbalanced elements".into(),
                    )));
                }
                return Ok(true);
            },
        }
        Ok(false)
    }
}

/// Text emitted by a run-control element in the Word namespace.
fn word_control_character(local: &[u8]) -> Option<char> {
    match local {
        b"tab" => Some('\t'),
        b"br" | b"cr" => Some('\n'),
        b"noBreakHyphen" => Some('\u{2011}'),
        b"softHyphen" => Some('\u{00ad}'),
        _ => None,
    }
}

#[cfg(test)]
#[expect(
    clippy::ref_option,
    clippy::option_option,
    reason = "the differential oracle uses the original fragment-prefix representation"
)]
fn word_special_character(
    namespace: &ResolveResult<'_>,
    name: QName<'_>,
    fragment_prefix: &Option<Option<Vec<u8>>>,
) -> Option<char> {
    if is_fragment_word_name(namespace, name, b"tab", fragment_prefix) {
        Some('\t')
    } else if is_fragment_word_name(namespace, name, b"br", fragment_prefix)
        || is_fragment_word_name(namespace, name, b"cr", fragment_prefix)
    {
        Some('\n')
    } else if is_fragment_word_name(namespace, name, b"noBreakHyphen", fragment_prefix) {
        Some('\u{2011}')
    } else if is_fragment_word_name(namespace, name, b"softHyphen", fragment_prefix) {
        Some('\u{00ad}')
    } else {
        None
    }
}

/// The character of a `w:sym` for the differential oracles, resolved with
/// quick-xml's own resolver.
#[cfg(test)]
#[expect(
    clippy::ref_option,
    clippy::option_option,
    reason = "the differential oracle uses the original fragment-prefix representation"
)]
fn oracle_symbol(
    resolver: &quick_xml::name::NamespaceResolver,
    namespace: &ResolveResult<'_>,
    element: &quick_xml::events::BytesStart<'_>,
    fragment_prefix: &Option<Option<Vec<u8>>>,
) -> Option<char> {
    if !is_fragment_word_name(namespace, element.name(), b"sym", fragment_prefix) {
        return None;
    }
    symbol(element, &|prefix| {
        let mut name = prefix.map_or_else(Vec::new, |prefix| [prefix, b":"].concat());
        name.extend_from_slice(b"char");
        let name = QName(&name);
        let (namespace, _) = resolver.resolve_element(name);
        is_fragment_word_name(&namespace, name, b"char", fragment_prefix)
    })
}

impl Paragraph {
    /// Get the text content of this paragraph.
    ///
    /// Concatenates all text from all runs in the paragraph.
    ///
    /// # Performance
    ///
    /// Uses streaming XML parsing with pre-allocated buffer to extract text efficiently.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn text(&self) -> Result<String> {
        let _parser_admission = self.parser_admission()?;
        extract_word_text_with_bindings(self.xml_bytes(), &self.xml_data.inherited_namespaces()?)
    }
}

/// Differential oracle: the earlier production `for_each_word_text_chunk`
/// (eager resolution of every element name, per-candidate `QName` splitting),
/// with the namespace machinery swapped for quick-xml's own `NsReader` resolver
/// so the oracle does not share the binding tracker it is checking.
/// [`extract_word_text_nsreader_oracle`] predates the production path's
/// decoding of every general reference, so it is the wrong oracle for a
/// reference outside `w:t`; this one is not.
#[cfg(test)]
fn extract_word_text_base_oracle(xml_bytes: &[u8]) -> Result<String> {
    let mut result = String::new();
    let mut append = |chunk: &str| -> Result<()> {
        result.push_str(chunk);
        Ok(())
    };
    let mut reader = NsReader::from_reader(xml_bytes);
    let mut fragment_prefix: Option<Option<Vec<u8>>> = None;
    let mut depth = 0usize;
    let mut nodes = 0usize;
    let mut text_depth = None;
    let mut tabs_depth = None;
    let mut deleted_depth = None;

    loop {
        let event = reader
            .read_event()
            .map_err(|error| Error::Xml(error.to_string()))?;
        let namespace = match &event {
            Event::Start(element) | Event::Empty(element) => {
                reader.resolver().resolve_element(element.name()).0
            },
            Event::End(element) => reader.resolver().resolve_element(element.name()).0,
            _ => ResolveResult::Unbound,
        };

        if fragment_prefix.is_none()
            && let Event::Start(element) = &event
            && !matches!(namespace, ResolveResult::Bound(_))
        {
            let prefix = element.name().prefix().map(|prefix| prefix.into_inner());
            fragment_prefix = Some(match prefix {
                Some(prefix) => Some(checked_text_vec_clone(
                    prefix,
                    "Word text namespace prefix",
                )?),
                None => None,
            });
        }

        match event {
            Event::Start(element) => {
                nodes = nodes.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("Word XML element counter overflow".to_string())
                })?;
                if nodes > MAX_TEXT_SCAN_NODES {
                    return Err(Error::InvalidFormat(format!(
                        "Word XML exceeds {MAX_TEXT_SCAN_NODES} elements"
                    )));
                }
                depth = depth.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("Word XML nesting is too deep".to_string())
                })?;
                if depth > MAX_TEXT_SCAN_DEPTH {
                    return Err(Error::InvalidFormat(format!(
                        "Word XML nesting exceeds the {MAX_TEXT_SCAN_DEPTH} depth limit"
                    )));
                }
                if is_fragment_word_name(&namespace, element.name(), b"tabs", &fragment_prefix) {
                    tabs_depth = Some(depth);
                }
                if deleted_depth.is_none()
                    && [&b"del"[..], b"moveFrom"].iter().any(|local| {
                        is_fragment_word_name(&namespace, element.name(), local, &fragment_prefix)
                    })
                {
                    deleted_depth = Some(depth);
                }
                if deleted_depth.is_some() {
                    continue;
                }
                if text_depth.is_none()
                    && is_fragment_word_name(&namespace, element.name(), b"t", &fragment_prefix)
                {
                    text_depth = Some(depth);
                } else if tabs_depth.is_none()
                    && let Some(character) =
                        word_special_character(&namespace, element.name(), &fragment_prefix)
                            .or_else(|| {
                                let resolver = reader.resolver();
                                let shown = deleted_depth.is_none().then_some(&element)?;
                                oracle_symbol(resolver, &namespace, shown, &fragment_prefix)
                            })
                {
                    let mut encoded = [0_u8; 4];
                    append(character.encode_utf8(&mut encoded))?;
                }
            },
            Event::Empty(element) => {
                nodes = nodes.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("Word XML element counter overflow".to_string())
                })?;
                if nodes > MAX_TEXT_SCAN_NODES {
                    return Err(Error::InvalidFormat(format!(
                        "Word XML exceeds {MAX_TEXT_SCAN_NODES} elements"
                    )));
                }
                if deleted_depth.is_none()
                    && tabs_depth.is_none()
                    && let Some(character) =
                        word_special_character(&namespace, element.name(), &fragment_prefix)
                            .or_else(|| {
                                let resolver = reader.resolver();
                                let shown = deleted_depth.is_none().then_some(&element)?;
                                oracle_symbol(resolver, &namespace, shown, &fragment_prefix)
                            })
                {
                    let mut encoded = [0_u8; 4];
                    append(character.encode_utf8(&mut encoded))?;
                }
            },
            Event::Text(text) if text_depth.is_some() => {
                append_xml_text_chunks(text.as_ref(), &mut append)?;
            },
            Event::CData(text) if text_depth.is_some() => {
                append_xml_text_chunks_without_entities(text.as_ref(), &mut append)?;
            },
            Event::GeneralRef(reference) => {
                let decoded = decode_word_xml_reference(&reference)?;
                if text_depth.is_some() {
                    append_utf8_str_chunks(&decoded, &mut append)?;
                }
            },
            Event::End(element) => {
                if tabs_depth == Some(depth) {
                    tabs_depth = None;
                }
                if deleted_depth == Some(depth) {
                    deleted_depth = None;
                }
                if text_depth == Some(depth)
                    && is_fragment_word_name(&namespace, element.name(), b"t", &fragment_prefix)
                {
                    text_depth = None;
                }
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| Error::InvalidFormat("invalid Word XML nesting".to_string()))?;
            },
            Event::Eof if depth != 0 || text_depth.is_some() => {
                return Err(Error::InvalidFormat("unterminated Word XML".to_string()));
            },
            Event::Eof => break,
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_) => {},
        }
    }
    Ok(result)
}

/// Differential oracle: the earlier `NsReader` implementation of
/// [`extract_word_text`], retained test-only so the tracker-driven path is
/// pinned byte-for-byte against it (the litchi-odt pattern, where the oracle
/// stayed in production because other APIs used it; here nothing else needs
/// it).
#[cfg(test)]
fn extract_word_text_nsreader_oracle(xml_bytes: &[u8]) -> Result<String> {
    let mut reader = NsReader::from_reader(xml_bytes);
    let mut result = String::with_capacity(xml_bytes.len() / 8);
    let mut fragment_prefix: Option<Option<Vec<u8>>> = None;
    let mut depth = 0usize;
    let mut nodes = 0usize;
    let mut text_depth = None;
    let mut tabs_depth = None;
    let mut deleted_depth = None;

    loop {
        let event = reader
            .read_event()
            .map_err(|error| Error::Xml(error.to_string()))?;
        let (namespace, event) = reader.resolver().resolve_event(event);

        if fragment_prefix.is_none()
            && let Event::Start(element) = &event
            && !matches!(namespace, ResolveResult::Bound(_))
        {
            fragment_prefix = Some(
                element
                    .name()
                    .prefix()
                    .map(|prefix| prefix.into_inner().to_vec()),
            );
        }

        match event {
            Event::Start(element) => {
                nodes = nodes.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("Word XML element counter overflow".to_string())
                })?;
                if nodes > MAX_TEXT_SCAN_NODES {
                    return Err(Error::InvalidFormat(format!(
                        "Word XML exceeds {MAX_TEXT_SCAN_NODES} elements"
                    )));
                }
                depth = depth.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("Word XML nesting is too deep".to_string())
                })?;
                if depth > MAX_TEXT_SCAN_DEPTH {
                    return Err(Error::InvalidFormat(format!(
                        "Word XML nesting exceeds the {MAX_TEXT_SCAN_DEPTH} depth limit"
                    )));
                }
                if is_fragment_word_name(&namespace, element.name(), b"tabs", &fragment_prefix) {
                    tabs_depth = Some(depth);
                }
                if deleted_depth.is_none()
                    && [&b"del"[..], b"moveFrom"].iter().any(|local| {
                        is_fragment_word_name(&namespace, element.name(), local, &fragment_prefix)
                    })
                {
                    deleted_depth = Some(depth);
                }
                if deleted_depth.is_some() {
                    continue;
                }
                if text_depth.is_none()
                    && is_fragment_word_name(&namespace, element.name(), b"t", &fragment_prefix)
                {
                    text_depth = Some(depth);
                } else if tabs_depth.is_none()
                    && let Some(character) =
                        word_special_character(&namespace, element.name(), &fragment_prefix)
                            .or_else(|| {
                                let resolver = reader.resolver();
                                let shown = deleted_depth.is_none().then_some(&element)?;
                                oracle_symbol(resolver, &namespace, shown, &fragment_prefix)
                            })
                {
                    result.push(character);
                }
            },
            Event::Empty(element) => {
                nodes = nodes.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("Word XML element counter overflow".to_string())
                })?;
                if nodes > MAX_TEXT_SCAN_NODES {
                    return Err(Error::InvalidFormat(format!(
                        "Word XML exceeds {MAX_TEXT_SCAN_NODES} elements"
                    )));
                }
                if deleted_depth.is_none()
                    && tabs_depth.is_none()
                    && let Some(character) =
                        word_special_character(&namespace, element.name(), &fragment_prefix)
                            .or_else(|| {
                                let resolver = reader.resolver();
                                let shown = deleted_depth.is_none().then_some(&element)?;
                                oracle_symbol(resolver, &namespace, shown, &fragment_prefix)
                            })
                {
                    result.push(character);
                }
            },
            Event::Text(text) if text_depth.is_some() => {
                let decoded = text
                    .xml_content(XmlVersion::Explicit1_0)
                    .map_err(|error| Error::Xml(error.to_string()))?;
                let unescaped = quick_xml::escape::unescape(&decoded)
                    .map_err(|error| Error::Xml(error.to_string()))?;
                result.push_str(&unescaped);
            },
            Event::CData(text) if text_depth.is_some() => {
                let decoded = text
                    .xml_content(XmlVersion::Explicit1_0)
                    .map_err(|error| Error::Xml(error.to_string()))?;
                result.push_str(&decoded);
            },
            Event::GeneralRef(reference) if text_depth.is_some() => {
                result.push_str(&decode_xml_reference(&reference)?);
            },
            Event::End(element) => {
                if tabs_depth == Some(depth) {
                    tabs_depth = None;
                }
                if deleted_depth == Some(depth) {
                    deleted_depth = None;
                }
                if text_depth == Some(depth)
                    && is_fragment_word_name(&namespace, element.name(), b"t", &fragment_prefix)
                {
                    text_depth = None;
                }
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| Error::InvalidFormat("invalid Word XML nesting".to_string()))?;
            },
            Event::Eof if depth != 0 || text_depth.is_some() => {
                return Err(Error::InvalidFormat("unterminated Word XML".to_string()));
            },
            Event::Eof => break,
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_)
            | Event::GeneralRef(_) => {},
        }
    }
    result.shrink_to_fit();
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::path::{Path, PathBuf};

    /// Transitional (loose) and strict WordprocessingML namespace URIs.
    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const W_STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";

    /// Differential parity: the tracker-driven path and the `NsReader`
    /// oracle must agree on the extracted text or fail with a
    /// byte-identical error string.
    fn assert_extract_parity(xml: &[u8]) {
        let tracker = extract_word_text(xml);
        let oracle = extract_word_text_nsreader_oracle(xml);
        match (tracker, oracle) {
            (Ok(tracker), Ok(oracle)) => {
                assert_eq!(tracker, oracle, "tracker/oracle extracted text diverges")
            },
            (Err(tracker), Err(oracle)) => assert_eq!(
                tracker.to_string(),
                oracle.to_string(),
                "tracker/oracle error strings diverge"
            ),
            (tracker, oracle) => {
                panic!("tracker/oracle outcome mismatch: {tracker:?} vs {oracle:?}")
            },
        }
    }

    #[test]
    fn tracker_path_matches_oracle_on_core_extraction() {
        let fixtures: Vec<(String, &str)> = vec![
            // Plain run text.
            (
                format!(r#"<w:p xmlns:w="{W}"><w:r><w:t>Hello</w:t></w:r></w:p>"#),
                "Hello",
            ),
            // All five special characters, as Empty and Start/End elements.
            (
                format!(
                    r#"<w:p xmlns:w="{W}"><w:r><w:tab/><w:br/><w:cr></w:cr><w:noBreakHyphen/><w:softHyphen/></w:r></w:p>"#
                ),
                "\t\n\n\u{2011}\u{00ad}",
            ),
            // Strict-namespace matching: strict `w:t` is extracted.
            (
                format!(r#"<w:p xmlns:w="{W_STRICT}"><w:r><w:t>S</w:t></w:r></w:p>"#),
                "S",
            ),
            // Bare fragment fallback: `w` never declared, the first unbound
            // Start fixes the fragment prefix and `w:t` matches through it.
            (r#"<w:p><w:r><w:t>Hi</w:t></w:r></w:p>"#.to_string(), "Hi"),
            // Unprefixed bare fragment: the first unbound Start has no
            // prefix, so unprefixed `t` matches the fallback.
            (r#"<p><r><t>Hi</t></r></p>"#.to_string(), "Hi"),
            // Prefix shadowing at depth: the rebound scope's `w:t` resolves
            // to the foreign URI and is skipped; the outer binding resumes.
            (
                format!(
                    r#"<w:p xmlns:w="{W}"><w:r><w:t>A</w:t></w:r><w:r xmlns:w="urn:foreign"><w:t>B</w:t></w:r><w:r><w:t>C</w:t></w:r></w:p>"#
                ),
                "AC",
            ),
            // Special characters under the shadowed prefix are skipped too.
            (
                format!(
                    r#"<w:p xmlns:w="{W}"><w:r><w:t>A</w:t><w:tab/></w:r><w:r xmlns:w="urn:foreign"><w:tab/></w:r><w:r><w:t>C</w:t></w:r></w:p>"#
                ),
                "A\tC",
            ),
        ];
        for (xml, expected) in &fixtures {
            assert_extract_parity(xml.as_bytes());
            assert_eq!(
                extract_word_text(xml.as_bytes()).unwrap(),
                *expected,
                "unexpected extracted text for {xml}"
            );
        }
    }

    #[test]
    fn tracker_path_matches_oracle_on_subtle_namespace_fallbacks() {
        // These cases exercise interactions between the fragment-prefix
        // fallback and binding scopes whose pinned outcome is subtle (an
        // emptied default binding captures the fallback; an emptied prefix
        // binding matches a previously captured prefix); parity with the
        // oracle is the assertion, no hardcoded text.
        let fixtures: Vec<String> = vec![
            // Default-namespace redefinition and unset.
            format!(r#"<p xmlns="{W}"><t>A</t><d xmlns=""><t>B</t></d><t>C</t></p>"#),
            // Emptied prefix binding (`xmlns:w=""`) after the prefix
            // resolved properly: the emptied scope's names resolve
            // `Unknown("w")`, which the fragment fallback may still match.
            format!(
                r#"<w:p xmlns:w="{W}"><w:r><w:t>A</w:t></w:r><w:r xmlns:w=""><w:t>B</w:t></w:r></w:p>"#
            ),
            // An unbound root with a properly bound block inside: the bound
            // `w:t` wins through the namespace match, not the fallback.
            format!(r#"<p xmlns:w="{W}"><w:r><w:t>in</w:t></w:r><r><t>out</t></r></p>"#),
            // An `Empty` element carrying a declaration: its push and
            // deferred pop bracket the event itself.
            format!(
                r#"<w:p xmlns:w="{W}"><w:marker xmlns:w="urn:foreign"/><w:r><w:t>After</w:t></w:r></w:p>"#
            ),
            // An attribute *value* containing the substring `xmlns` must not
            // disturb the binding scan outcome.
            format!(r#"<w:p xmlns:w="{W}"><w:r w:id="xmlns:shadow"><w:t>A</w:t></w:r></w:p>"#),
            // CDATA and a general entity reference inside and outside `w:t`.
            format!(
                r#"<w:p xmlns:w="{W}"><w:r><w:t>x<![CDATA[<raw>]]>&amp;y</w:t></w:r><w:instrText><![CDATA[skip]]></w:instrText></w:p>"#
            ),
            // Mixed loose root and strict inner binding.
            format!(
                r#"<w:p xmlns:w="{W}"><w:r><w:t>A</w:t></w:r><w:s xmlns:w="{W_STRICT}"><w:t>B</w:t></w:s></w:p>"#
            ),
        ];
        for xml in &fixtures {
            assert_extract_parity(xml.as_bytes());
        }
    }

    #[test]
    fn tracker_path_matches_oracle_on_namespace_errors() {
        let xml_ns = "http://www.w3.org/XML/1998/namespace";
        let xmlns_ns = "http://www.w3.org/2000/xmlns/";
        let error_fixtures: Vec<String> = vec![
            // Declaring the `xmlns` prefix itself.
            format!(r#"<w:p xmlns:w="{W}" xmlns:xmlns="urn:example:x"><w:t>x</w:t></w:p>"#),
            // Binding `xml` to a foreign URI.
            format!(r#"<w:p xmlns:w="{W}" xmlns:xml="urn:example:x"><w:t>x</w:t></w:p>"#),
            // Binding another prefix to the reserved xml URI.
            format!(r#"<w:p xmlns:w="{W}" xmlns:q="{xml_ns}"><w:t>x</w:t></w:p>"#),
            // Binding a prefix to the reserved xmlns URI.
            format!(r#"<w:p xmlns:w="{W}" xmlns:q="{xmlns_ns}"><w:t>x</w:t></w:p>"#),
            // The same failure mid-stream after extractable text: the push
            // error preempts the event exactly where the `NsReader` read
            // error did.
            format!(
                r#"<w:p xmlns:w="{W}"><w:r><w:t>A</w:t></w:r><w:r xmlns:xml="urn:example:x"><w:t>B</w:t></w:r></w:p>"#
            ),
            // A namespace error on an `Empty` element.
            format!(
                r#"<w:p xmlns:w="{W}"><w:r><w:t>A</w:t></w:r><w:tab xmlns:xmlns="urn:x"/></w:p>"#
            ),
        ];
        for xml in &error_fixtures {
            assert_extract_parity(xml.as_bytes());
            assert!(
                extract_word_text(xml.as_bytes()).is_err(),
                "expected an error for {xml}"
            );
        }
        // Rebinding `xml` to its reserved URI is a no-op, not an error.
        let benign = format!(r#"<w:p xmlns:w="{W}" xmlns:xml="{xml_ns}"><w:t>x</w:t></w:p>"#);
        assert_extract_parity(benign.as_bytes());
        assert_eq!(extract_word_text(benign.as_bytes()).unwrap(), "x");

        // Declaration-limit parity (`xmlns:w` accounts for one declaration
        // on the tag): 256 declarations pass, 257 fail identically.
        let declarations = |count: usize| {
            (0..count)
                .map(|index| format!(r#"xmlns:d{index}="urn:example:{index}""#))
                .collect::<Vec<_>>()
                .join(" ")
        };
        let within_limit = format!(
            r#"<w:p xmlns:w="{W}" {}><w:t>x</w:t></w:p>"#,
            declarations(255)
        );
        assert_extract_parity(within_limit.as_bytes());
        assert_eq!(extract_word_text(within_limit.as_bytes()).unwrap(), "x");
        let over_limit = format!(
            r#"<w:p xmlns:w="{W}" {}><w:t>x</w:t></w:p>"#,
            declarations(256)
        );
        assert_extract_parity(over_limit.as_bytes());
        assert!(extract_word_text(over_limit.as_bytes()).is_err());
    }

    #[test]
    fn tracker_path_matches_oracle_on_malformed_and_limited_xml() {
        // Unterminated document: the Eof structural check fires identically.
        let unterminated = format!(r#"<w:p xmlns:w="{W}"><w:r><w:t>unfinished"#);
        assert_extract_parity(unterminated.as_bytes());
        // Tokenizer error mid-tag.
        let broken = format!(r#"<w:p xmlns:w="{W}"><w:t a=">#</w:p>"#);
        assert_extract_parity(broken.as_bytes());
        // Depth limit: 129 nested elements exceed MAX_TEXT_SCAN_DEPTH = 128.
        let deep = format!(
            r#"<w:p xmlns:w="{W}">{}x{}</w:p>"#,
            "<w:a>".repeat(MAX_TEXT_SCAN_DEPTH + 1),
            "</w:a>".repeat(MAX_TEXT_SCAN_DEPTH + 1),
        );
        assert_extract_parity(deep.as_bytes());
        let error = extract_word_text(deep.as_bytes()).unwrap_err();
        assert_eq!(
            error.to_string(),
            extract_word_text_nsreader_oracle(deep.as_bytes())
                .unwrap_err()
                .to_string()
        );
        assert!(error.to_string().contains("depth limit"));
    }

    #[test]
    fn tracker_path_matches_oracle_on_docx_corpus() {
        let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
        let mut files = Vec::new();
        collect_docx_corpus(&root, &mut files);
        files.sort();
        assert!(!files.is_empty(), "no .docx corpus fixtures discovered");
        let mut compared = 0usize;
        for path in &files {
            let Some(document_xml) = docx_document_xml(path) else {
                continue;
            };
            assert_extract_parity(&document_xml);
            compared += 1;
        }
        assert!(
            compared > 0,
            "no .docx corpus fixtures yielded word/document.xml"
        );
        eprintln!("corpus parity compared over {compared} document parts");
    }

    /// The paragraph-separated extraction writes the separator before each
    /// top-level paragraph after the first: an empty paragraph adds an empty
    /// segment, table-cell paragraphs are paragraphs, and a text box's
    /// paragraph stays inside the paragraph that anchors it.
    #[test]
    fn tab_stop_definitions_are_not_text_but_tab_characters_are() {
        for namespace in [W, W_STRICT] {
            let xml = format!(
                r#"<w:document xmlns:w="{namespace}"><w:body><w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="360"/><w:tab w:val="right" w:pos="9070"/></w:tabs></w:pPr><w:r><w:t>a</w:t></w:r><w:r><w:tab/><w:t>b</w:t></w:r></w:p><w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr></w:p></w:body></w:document>"#
            );
            assert_eq!(extract_word_text(xml.as_bytes()).unwrap(), "a\tb");
            assert_eq!(
                extract_word_paragraph_text(xml.as_bytes(), "\n").unwrap(),
                "a\tb\n"
            );
            assert_extract_parity(xml.as_bytes());
            assert_eq!(
                extract_word_text_base_oracle(xml.as_bytes()).unwrap(),
                "a\tb"
            );
        }
    }

    #[test]
    fn paragraph_text_separates_top_level_paragraphs() {
        let xml = format!(
            r#"<w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t>a</w:t></w:r></w:p><w:p/><w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>X</w:t></w:r><w:r><w:pict><w:txbxContent><w:p><w:r><w:t>inner</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></w:p><w:p><w:r><w:t>z</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
        );
        assert_eq!(
            extract_word_paragraph_text(xml.as_bytes(), "\n").unwrap(),
            "a\n\ncell\nXinner\nz"
        );
        assert_eq!(
            extract_word_paragraph_text(xml.as_bytes(), " | ").unwrap(),
            "a |  | cell | Xinner | z"
        );
        // A paragraph under a foreign prefix binding is not a Word paragraph.
        let foreign = format!(
            r#"<w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t>a</w:t></w:r></w:p><f:p xmlns:f="urn:foreign"/><w:p><w:r><w:t>b</w:t></w:r></w:p></w:body></w:document>"#
        );
        assert_eq!(
            extract_word_paragraph_text(foreign.as_bytes(), "\n").unwrap(),
            "a\nb"
        );
    }

    #[test]
    fn paragraph_text_fails_on_malformed_xml_as_the_plain_extraction_does() {
        for xml in [
            format!(r#"<w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t>a</w:t></w:r>"#),
            "<w:document>".to_string(),
            format!(r#"<w:p xmlns:w="{W}"><w:r><w:t>&bogus;</w:t></w:r></w:p>"#),
        ] {
            let plain = extract_word_text(xml.as_bytes()).unwrap_err();
            let separated = extract_word_paragraph_text(xml.as_bytes(), "\n").unwrap_err();
            assert_eq!(separated.to_string(), plain.to_string(), "{xml}");
        }
    }

    /// Over the corpus: with an empty separator the paragraph-separated
    /// extraction is the plain extraction, and with `\n` it is the texts of
    /// the paragraphs the range scanner finds, joined by `\n`.
    #[test]
    fn paragraph_text_matches_the_paragraph_scanner_on_the_corpus() {
        let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
        let mut files = Vec::new();
        collect_docx_corpus(&root, &mut files);
        files.sort();
        let mut compared = 0usize;
        for path in &files {
            let Some(document_xml) = docx_document_xml(path) else {
                continue;
            };
            assert_eq!(
                strict_outcome(extract_word_paragraph_text(&document_xml, "")),
                strict_outcome(extract_word_text(&document_xml)),
                "{}",
                path.display()
            );
            let Ok(separated) = extract_word_paragraph_text(&document_xml, "\n") else {
                continue;
            };
            let paragraphs =
                crate::parts::document_part::document_paragraphs(std::sync::Arc::new(document_xml))
                    .unwrap();
            let joined = paragraphs
                .iter()
                .map(|paragraph| paragraph.text().unwrap())
                .collect::<Vec<_>>()
                .join("\n");
            assert_eq!(separated, joined, "{}", path.display());
            compared += 1;
        }
        assert!(compared > 50, "{compared}");
    }

    /// The complete outcome, error variant included.
    fn strict_outcome(result: Result<String>) -> String {
        match result {
            Ok(text) => format!("ok {text:?}"),
            Err(error) => format!("err {error} | {error:?}"),
        }
    }

    fn assert_strict_parity(xml: &[u8]) {
        assert_eq!(
            strict_outcome(extract_word_text(xml)),
            strict_outcome(extract_word_text_base_oracle(xml)),
            "text scan diverged from the base production oracle on {}",
            String::from_utf8_lossy(&xml[..xml.len().min(200)])
        );
    }

    /// A small deterministic generator for reproducible mutations.
    struct Mutator(u64);

    impl Mutator {
        fn below(&mut self, bound: usize) -> usize {
            // xorshift64*
            self.0 ^= self.0 >> 12;
            self.0 ^= self.0 << 25;
            self.0 ^= self.0 >> 27;
            let value = self.0.wrapping_mul(0x2545_F491_4F6C_DD1D);
            usize::try_from(value % u64::try_from(bound.max(1)).unwrap()).unwrap()
        }

        fn mutate(&mut self, xml: &[u8]) -> Vec<u8> {
            const BYTES: &[u8] = b"<>/=\"':x \0&;tw";
            const SNIPPETS: &[&str] = &[
                "<w:t>",
                "</w:t>",
                "<w:t/>",
                "<w:tab/>",
                "<w:br></w:br>",
                "<w:softHyphen/>",
                "<t>",
                "</t>",
                " xmlns:w=\"urn:foreign\"",
                " xmlns=\"\"",
                " xmlns=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"",
                " xmlns:w=\"\"",
                " xmlns:w=\"http://purl.oclc.org/ooxml/wordprocessingml/main\"",
                " xmlns:xmlns=\"urn:x\"",
                "<![CDATA[c]]>",
                "&amp;",
                "&#x41;",
                "&bogus;",
                "\r\n",
            ];
            let mut out = xml.to_vec();
            if out.is_empty() {
                return out;
            }
            match self.below(5) {
                0 | 1 => {
                    let at = self.below(out.len());
                    out[at] = BYTES[self.below(BYTES.len())];
                },
                2 => {
                    let at = self.below(out.len());
                    let end = (at + 1 + self.below(16)).min(out.len());
                    out.drain(at..end);
                },
                3 => {
                    let at = self.below(out.len() + 1);
                    let snippet = SNIPPETS[self.below(SNIPPETS.len())].as_bytes();
                    out.splice(at..at, snippet.iter().copied());
                },
                _ => out.truncate(self.below(out.len())),
            }
            out
        }
    }

    #[test]
    fn lazy_resolution_matches_oracle_on_name_shapes_and_shadowing() {
        let fixtures: Vec<String> = vec![
            // Two colons, an empty prefix and a trailing colon split at the
            // first colon, as `QName` splits them.
            format!(
                r#"<w:p xmlns:w="{W}"><w:r><w:t:x>A</w:t:x><:t>B</:t><w:>C</w:><w:t>D</w:t></w:r></w:p>"#
            ),
            r#"<w:p><w:r><w:t:x>A</w:t:x><:t>B</:t><w:t>D</w:t></w:r></w:p>"#.to_string(),
            r#"<:p><:t>A</:t><t>B</t></:p>"#.to_string(),
            // The text element's own declaration shadows it, so its end tag
            // resolves in that scope.
            format!(
                r#"<w:p xmlns:w="{W}"><w:r><w:t xmlns:w="urn:x">A</w:t><w:t>B</w:t></w:r></w:p>"#
            ),
            format!(
                r#"<w:p xmlns:w="urn:x"><w:r><w:t xmlns:w="{W}">A</w:t><w:t>B</w:t></w:r></w:p>"#
            ),
            // Special characters as start, end and empty tags, bound, shadowed
            // and unbound.
            format!(
                r#"<w:p xmlns:w="{W}"><w:tab></w:tab><w:br xmlns:w="urn:x"/><w:cr/><q:tab xmlns:q="{W}"/></w:p>"#
            ),
            r#"<w:p><w:tab/><w:noBreakHyphen></w:noBreakHyphen><x:tab/></w:p>"#.to_string(),
            // The fragment prefix is fixed by the first start tag that is not
            // bound, wherever it is.
            format!(r#"<w:p xmlns:w="{W}"><w:r><x:r><x:t>A</x:t><w:t>B</w:t></x:r></w:r></w:p>"#),
            format!(r#"<w:p xmlns:w="{W}"><w:r><r xmlns=""><t>A</t></r><w:t>B</w:t></w:r></w:p>"#),
            format!(r#"<p xmlns="{W}"><r><t>A</t></r><r xmlns=""><t>B</t><tab/></r></p>"#),
            // More prefixes than the tracker's resolution cache holds.
            format!(
                r#"<a:p xmlns:a="{W}" xmlns:b="{W}" xmlns:c="{W}" xmlns:d="{W}" xmlns:e="{W}"><a:t>1</a:t><b:t>2</b:t><c:tab/><d:t>3</d:t><e:t>4</e:t><a:t>5</a:t><e:br/></a:p>"#
            ),
            // A prefix redeclared and restored around text.
            format!(
                r#"<w:p xmlns:w="{W}"><w:t>1</w:t><w:r xmlns:w="urn:x"><w:t>2</w:t><w:s xmlns:w="{W}"><w:t>3</w:t></w:s><w:t>4</w:t></w:r><w:t>5</w:t></w:p>"#
            ),
        ];
        for xml in &fixtures {
            assert_strict_parity(xml.as_bytes());
        }
    }

    #[test]
    fn lazy_resolution_matches_oracle_on_mutated_documents_and_fragments() {
        let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
        let mut files = Vec::new();
        collect_docx_corpus(&root, &mut files);
        files.sort();
        let mut mutator = Mutator(0x0754_7E57_0000_0001);
        let mut compared = 0usize;
        for path in &files {
            let Some(document_xml) = docx_document_xml(path) else {
                continue;
            };
            if document_xml.len() > 256 * 1024 {
                continue;
            }
            // Paragraph fragments, as `Paragraph::text` scans them.
            let mut fragments = Vec::new();
            let _ = crate::namespace::scan_word_element_ranges(
                &document_xml,
                &[b"p".as_slice()],
                |_, start, length| {
                    let start = usize::try_from(start).unwrap();
                    let end = start + usize::try_from(length).unwrap();
                    if fragments.len() < 12 {
                        fragments.push(document_xml[start..end].to_vec());
                    }
                    Ok(())
                },
            );
            for fragment in &fragments {
                assert_strict_parity(fragment);
                for _ in 0..4 {
                    assert_strict_parity(&mutator.mutate(fragment));
                    compared += 1;
                }
            }
            for _ in 0..12 {
                let mut mutated = mutator.mutate(&document_xml);
                mutated = mutator.mutate(&mutated);
                assert_strict_parity(&mutated);
                compared += 1;
            }
        }
        assert!(compared > 1_000, "{compared}");
    }

    fn collect_docx_corpus(directory: &Path, files: &mut Vec<PathBuf>) {
        let Ok(entries) = std::fs::read_dir(directory) else {
            return;
        };
        for entry in entries.flatten() {
            let path = entry.path();
            if path.is_dir() {
                collect_docx_corpus(&path, files);
            } else if path
                .extension()
                .is_some_and(|extension| extension == "docx")
            {
                files.push(path);
            }
        }
    }

    fn docx_document_xml(path: &Path) -> Option<Vec<u8>> {
        let bytes = std::fs::read(path).ok()?;
        let reader = soapberry_zip::office::ArchiveReader::new(
            &bytes,
            soapberry_zip::office::ArchiveLimits::default(),
        )
        .ok()?;
        reader.read("word/document.xml").ok()
    }

    /// Outcome of `preflight_semantic_xml` for one input, as frozen text.
    fn preflight_semantic_xml_envelope_outcome(xml: &str) -> String {
        match preflight_semantic_xml(xml.as_bytes(), &mut || Ok(())) {
            Ok(_) => "Ok".to_owned(),
            Err(error) => format!("{error:?}"),
        }
    }

    #[test]
    fn preflight_semantic_xml_xml_envelope_matrix() {
        let rows: [(&str, &str, &str); 21] = [
            (
                "empty input",
                "",
                r#"InvalidFormat("semantic DOCX XML lacks an element root")"#,
            ),
            (
                "whitespace only",
                " \n",
                r#"InvalidFormat("semantic DOCX XML lacks an element root")"#,
            ),
            (
                "declaration only",
                r#"<?xml version="1.0" encoding="UTF-8"?>"#,
                r#"InvalidFormat("semantic DOCX XML lacks an element root")"#,
            ),
            (
                "empty-element root",
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#,
                "Ok",
            ),
            (
                "start and end root",
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p>"#,
                "Ok",
            ),
            (
                "root then whitespace",
                "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r/></w:p>\n ",
                "Ok",
            ),
            (
                "root then comment",
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p><!--c-->"#,
                "Ok",
            ),
            (
                "root then processing instruction",
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p><?pi x?>"#,
                "Ok",
            ),
            (
                "root then text",
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p>text"#,
                "Ok",
            ),
            (
                "root then a second identical root",
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p><w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p>"#,
                r#"InvalidFormat("semantic DOCX XML has multiple roots")"#,
            ),
            (
                "root then a foreign start element",
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p><foreign></foreign>"#,
                r#"InvalidFormat("semantic DOCX XML has multiple roots")"#,
            ),
            (
                "root then a foreign empty element",
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p><foreign/>"#,
                r#"InvalidFormat("semantic DOCX XML has multiple roots")"#,
            ),
            (
                "declaration after the root",
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p><?xml version="1.0" encoding="UTF-8"?>"#,
                "Ok",
            ),
            (
                "two declarations",
                r#"<?xml version="1.0" encoding="UTF-8"?><?xml version="1.0" encoding="UTF-8"?><w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p>"#,
                "Ok",
            ),
            (
                "comment before the declaration",
                r#"<!--c--><?xml version="1.0" encoding="UTF-8"?><w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p>"#,
                "Ok",
            ),
            (
                "text before the root",
                r#"text<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p>"#,
                "Ok",
            ),
            (
                "unterminated root",
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/>"#,
                r#"InvalidFormat("semantic DOCX XML has unbalanced elements")"#,
            ),
            (
                "stray end tag",
                r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p></w:p>"#,
                r#"Xml("ill-formed document: close tag `</w:p>` does not match any open tag")"#,
            ),
            (
                "document type declaration",
                r#"<!DOCTYPE x><w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p>"#,
                "Ok",
            ),
            (
                "top-level character data section",
                r#"<![CDATA[x]]><w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p>"#,
                "Ok",
            ),
            (
                "declaration then root",
                r#"<?xml version="1.0" encoding="UTF-8"?><w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p>"#,
                "Ok",
            ),
        ];
        for (name, xml, expected) in rows {
            assert_eq!(
                preflight_semantic_xml_envelope_outcome(xml),
                expected,
                "{name}"
            );
        }
    }
}
