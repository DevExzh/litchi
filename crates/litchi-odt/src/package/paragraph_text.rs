//! Replace projected paragraph text without serializing the body model.

use crate::Document;
use crate::body::xml;
use crate::constants::{ODF_CONTENT, ODF_MANIFEST};
use crate::core::{AuthoredXmlFragment, XmlSourcePart, XmlSplicePublication, private::XmlOffsets};
use crate::elements::parser::canonical_element_name;
use crate::elements::xml::{OFFICE_NAMESPACE, TEXT_NAMESPACE, is_bound};
use litchi_core::edit::{Refusal, RefusalKind};
use litchi_core::{Error, Result};
use litchi_odf_common::package::{
    MAX_CONTENT_REPLACEMENT_BYTES, replace_content_xml_spliced, splice,
};
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
};
use std::collections::BTreeMap;
use std::ops::Range;

/// The editable projection uses the lexical namespace resolver. Check the
/// entire part, including subtrees the paragraph selector skips, before
/// trusting its indices or writing UTF-8 under the producer's declaration.
pub(crate) fn check_source(source: &str) -> Result<()> {
    let mut reader = quick_xml::Reader::from_str(source);
    loop {
        match reader.read_event().map_err(invalid_xml)? {
            Event::Decl(decl) => {
                if let Some(encoding) = decl.encoding()
                    && !encoding
                        .map_err(|_| unsupported("invalid XML encoding declaration"))?
                        .eq_ignore_ascii_case(b"UTF-8")
                {
                    return Err(unsupported("paragraph edits require UTF-8 content.xml"));
                }
            },
            Event::Start(tag) | Event::Empty(tag) => {
                for attr in tag.attributes().with_checks(false) {
                    let attr = attr.map_err(|_| unsupported("invalid content.xml attribute"))?;
                    if attr.key.as_namespace_binding().is_none() {
                        continue;
                    }
                    if attr.value.contains(&b'&') {
                        return Err(unsupported(
                            "namespace references can change paragraph positions",
                        ));
                    }
                    // The projection also recognizes these literal names.
                    let expected = match attr.key.as_ref() {
                        b"xmlns:text" => TEXT_NAMESPACE,
                        b"xmlns:table" => crate::namespace::TABLENS.as_bytes(),
                        b"xmlns:office" => OFFICE_NAMESPACE,
                        _ => continue,
                    };
                    if attr.value.as_ref() != expected {
                        return Err(unsupported("an ODT paragraph namespace prefix is rebound"));
                    }
                }
            },
            Event::Eof => return Ok(()),
            _ => {},
        }
    }
}

pub(crate) fn replace<'a>(
    document: &mut Document,
    replacements: impl Iterator<Item = (usize, &'a str)>,
) -> Result<()> {
    let mut pending = replacements.peekable();
    let limit =
        usize::try_from(document.transaction_xml_limits().max_bytes()).unwrap_or(usize::MAX);
    while pending.peek().is_some() {
        let source = document.transaction_content_xml();
        let mut cursor = Paragraphs::new(source);
        let mut changes = BTreeMap::new();
        let mut size = source.len();
        // A replacement never changes paragraph order. Validate each request
        // in staging order, retaining only the last write at each position.
        while let Some(&(index, text)) = pending.peek() {
            xml::check_characters(text, "paragraph text")?;
            if text.contains('\r') {
                return Err(unsupported("use line feeds for paragraph line breaks"));
            }
            let change = cursor.find(index, text, limit)?;
            // The source proof for expanding a self-closing tag covers one
            // opening token and requires every byte outside it to match.
            if change.expand && !changes.is_empty() {
                break;
            }
            pending.next();
            let expand = change.expand;
            let delta = change.replacement.len();
            let removed = change.range.len();
            if let Some(old) = changes.insert(index, change) {
                size = size - old.replacement.len() + old.range.len();
            }
            size = (size - removed)
                .checked_add(delta)
                .filter(|&n| n <= limit)
                .ok_or_else(|| unsupported("replacement exceeds the content.xml byte limit"))?;
            if expand {
                break;
            }
        }
        changes.retain(|_, edit| source[edit.range.clone()] != edit.replacement);
        if !changes.is_empty() {
            publish(document, changes.into_values(), size, limit)?;
        }
    }
    Ok(())
}

struct Change {
    range: Range<usize>,
    replacement: String,
    expand: bool,
}

fn publish(
    document: &mut Document,
    changes: impl Iterator<Item = Change>,
    size: usize,
    limit: usize,
) -> Result<()> {
    let package = document.transaction_package();
    let source = document.transaction_content_xml();
    let part = XmlSourcePart::load(package, ODF_CONTENT)?;
    if part.bytes() != source.as_bytes() {
        return Err(unsupported(
            "the parsed content differs from the source XML",
        ));
    }
    let mut candidate = String::with_capacity(size);
    let mut publication = XmlSplicePublication::new(part.clone());
    let mut offset = 0;
    for Change {
        range,
        replacement,
        expand,
    } in changes
    {
        candidate.push_str(&source[offset..range.start]);
        candidate.push_str(&replacement);
        offset = range.end;
        let proof = part.checked_range(range.clone(), &source.as_bytes()[range])?;
        if expand {
            candidate.push_str(&source[offset..]);
            offset = source.len();
            publication = XmlSplicePublication::from_source_empty_expansion_candidate_with_limit(
                part,
                proof,
                candidate.as_bytes().to_vec(),
                limit,
            )?;
            break;
        }
        let fragment = if replacement.is_empty() {
            AuthoredXmlFragment::deletion()
        } else if replacement.starts_with('<') {
            AuthoredXmlFragment::markup(replacement.into_bytes())?
        } else {
            AuthoredXmlFragment::text(replacement.into_bytes())?
        };
        publication.replace(proof, fragment)?;
    }
    candidate.push_str(&source[offset..]);
    let bytes = if candidate.len() <= MAX_CONTENT_REPLACEMENT_BYTES {
        replace_content_xml_spliced(package, &candidate, publication)?
    } else {
        crate::core::rebuild_package_with_xml_splices(
            package,
            vec![publication],
            crate::transaction::MAX_PACKAGE_BYTES,
        )?
    };
    let updated = Document::from_bytes_with_xml_limits(bytes, document.transaction_xml_limits())?;
    // The common publisher copies auxiliary files verbatim, but on a ZIP
    // layout it cannot preserve it may have to regenerate the manifest.
    let target = updated.transaction_package();
    let has_manifest = package.has_file(ODF_MANIFEST)?;
    if has_manifest != target.has_file(ODF_MANIFEST)?
        || (has_manifest && package.get_file(ODF_MANIFEST)? != target.get_file(ODF_MANIFEST)?)
    {
        return Err(unsupported(
            "paragraph replacement would rewrite the package manifest",
        ));
    }
    *document = updated;
    Ok(())
}

struct Paragraphs<'a> {
    source: &'a str,
    reader: NsReader<&'a [u8]>,
    count: usize,
    in_body: bool,
}

impl<'a> Paragraphs<'a> {
    fn new(source: &'a str) -> Self {
        Self {
            source,
            reader: NsReader::from_str(source),
            count: 0,
            in_body: false,
        }
    }

    fn find(&mut self, index: usize, text: &str, limit: usize) -> Result<Change> {
        // Continue at the preceding closing tag for ascending positions.
        if index < self.count {
            *self = Self::new(self.source);
        }
        let source = self.source;
        let offsets = XmlOffsets::new(source);
        let reader = &mut self.reader;
        loop {
            let start = offsets.position(reader.buffer_position())?;
            let (namespace, event) = reader.read_resolved_event().map_err(invalid_xml)?;
            let empty = matches!(event, Event::Empty(_));
            let element = match event {
                Event::Start(element) | Event::Empty(element) => element,
                Event::End(element)
                    if is_bound(&namespace, OFFICE_NAMESPACE)
                        && element.local_name().as_ref() == b"text" =>
                {
                    self.in_body = false;
                    continue;
                },
                Event::Eof => {
                    return Err(Error::InvalidFormat(format!(
                        "Paragraph index {index} out of bounds (found {} paragraphs)",
                        self.count
                    )));
                },
                _ => continue,
            };
            if is_bound(&namespace, OFFICE_NAMESPACE) && element.local_name().as_ref() == b"text" {
                self.in_body = !empty;
                continue;
            }
            // Match the editable projection in Parser::ordered. Sections and
            // anchored stories contribute paragraphs, tables and lists do not.
            let name = element.name();
            let tag = canonical_element_name(&namespace, name.as_ref())?;
            match tag.as_ref() {
                "table:table" | "text:list" | "text:note-citation" => {
                    if !empty {
                        reader.read_to_end(name).map_err(invalid_xml)?;
                    }
                },
                "text:p" | "text:numbered-paragraph" if self.count != index => self.count += 1,
                "text:p" if self.in_body && is_bound(&namespace, TEXT_NAMESPACE) => {
                    let end = offsets.position(reader.buffer_position())?;
                    let opening = &source[start..end];
                    let qualified = xml::tag_name(opening);
                    self.count += 1;
                    let encoded = encode(qualified, text, limit)?;
                    if empty {
                        if text.is_empty() {
                            return Ok(Change {
                                range: start..end,
                                replacement: opening.to_owned(),
                                expand: false,
                            });
                        }
                        let open = opening
                            .strip_suffix("/>")
                            .ok_or_else(|| unsupported("invalid empty paragraph"))?;
                        return Ok(Change {
                            range: start..end,
                            replacement: format!("{open}>{encoded}</{qualified}>"),
                            expand: true,
                        });
                    }
                    let range = text_range(reader, offsets, end)?;
                    if !encoded.contains('<') || encoded.starts_with('<') {
                        return Ok(Change {
                            range,
                            replacement: encoded,
                            expand: false,
                        });
                    }
                    // A mixed fragment starting with character data and ending
                    // with markup needs a balanced enclosing element for audit.
                    let finish = offsets.position(reader.buffer_position())?;
                    let replacement = splice(
                        &source[start..finish],
                        range.start - start,
                        range.end - start,
                        &encoded,
                    )?;
                    return Ok(Change {
                        range: start..finish,
                        replacement,
                        expand: false,
                    });
                },
                "text:p" | "text:numbered-paragraph" => {
                    return Err(unsupported(
                        "expected a text paragraph in the document body",
                    ));
                },
                _ => {},
            }
        }
    }
}

fn encode(qualified: &str, text: &str, limit: usize) -> Result<String> {
    let mut out = String::new();
    if text.contains(['\t', '\n'])
        || text.starts_with(' ')
        || text.ends_with(' ')
        || text.contains("  ")
    {
        let Some((prefix, _)) = qualified.split_once(':') else {
            return Err(unsupported(
                "whitespace controls need a text namespace prefix",
            ));
        };
        // Every control repeats a source-provided prefix. Bound expansion
        // before allocating for a long prefix and many tabs or breaks.
        let controls = text.matches([' ', '\t', '\n']).count();
        if controls.saturating_mul(prefix.len() + 16) > limit {
            return Err(unsupported(
                "paragraph whitespace exceeds the content size limit",
            ));
        }
        xml::encode_text_with_prefix(&mut out, prefix, text);
    } else {
        xml::escape_into(&mut out, text);
    }
    Ok(out)
}

/// A single run can carry the replacement unambiguously. Leave its span,
/// markers and comments exactly where they are. Never flatten a field or
/// choose arbitrarily between differently formatted runs.
fn text_range(
    reader: &mut NsReader<&[u8]>,
    offsets: XmlOffsets<'_>,
    begin: usize,
) -> Result<Range<usize>> {
    let mut run = None::<Range<usize>>;
    let mut spans = 0;
    loop {
        let start = offsets.position(reader.buffer_position())?;
        let (namespace, event) = reader.read_resolved_event().map_err(invalid_xml)?;
        let text = is_bound(&namespace, TEXT_NAMESPACE);
        match event {
            Event::End(_) if spans == 0 => {
                return match run {
                    Some(range) => Ok(range),
                    None if start == begin => Ok(begin..begin),
                    None => Err(unsupported("no unambiguous text run in this paragraph")),
                };
            },
            Event::End(_) => {
                spans -= 1;
                continue;
            },
            Event::Start(tag)
                if text
                    && tag.local_name().as_ref() == b"span"
                    && !tag
                        .attributes()
                        .flatten()
                        .any(|attr| attr.key.as_namespace_binding().is_some()) =>
            {
                spans += 1;
                continue;
            },
            Event::Empty(tag)
                if text
                    && matches!(
                        tag.local_name().as_ref(),
                        b"bookmark" | b"bookmark-start" | b"bookmark-end"
                    ) =>
            {
                continue;
            },
            Event::Comment(_) => continue,
            Event::Empty(tag) if text && plain_control(reader, &tag) => {},
            Event::Text(_) | Event::GeneralRef(_) | Event::CData(_) => {},
            _ => return Err(unsupported("paragraph contains structured inline content")),
        }
        let range = run.get_or_insert(start..start);
        if range.end != start {
            return Err(unsupported("paragraph text is split across markup"));
        }
        range.end = offsets.position(reader.buffer_position())?;
    }
}

// Only the space count is part of the text. Do not discard IDs, tab
// references or extension attributes on whitespace controls.
fn plain_control(reader: &NsReader<&[u8]>, tag: &BytesStart<'_>) -> bool {
    match tag.local_name().as_ref() {
        b"tab" | b"line-break" => tag.attributes().next().is_none(),
        b"s" => tag.attributes().all(|attr| {
            attr.is_ok_and(|attr| {
                let (namespace, name) = reader.resolver().resolve_attribute(attr.key);
                is_bound(&namespace, TEXT_NAMESPACE) && name.as_ref() == b"c"
            })
        }),
        _ => false,
    }
}

fn invalid_xml(error: quick_xml::Error) -> Error {
    Error::InvalidFormat(format!("invalid ODT content.xml: {error}"))
}

fn unsupported(reason: &'static str) -> Error {
    Error::Refused(Refusal::new(
        RefusalKind::UnsupportedContent,
        "odt.replace_paragraph_at",
        reason,
    ))
}
