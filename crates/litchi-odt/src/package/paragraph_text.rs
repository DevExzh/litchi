//! Replace one projected paragraph's text without serializing the body model.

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
use std::ops::Range;

pub(crate) fn replace(document: &mut Document, index: usize, text: &str) -> Result<()> {
    xml::check_text(text, "paragraph text")?;
    if text.contains('\r') {
        return Err(unsupported("use line feeds for paragraph line breaks"));
    }
    let package = document.transaction_package();
    let part = XmlSourcePart::load(package, ODF_CONTENT)?;
    let source = document.transaction_content_xml();
    if part.bytes() != source.as_bytes() {
        return Err(unsupported(
            "the parsed content differs from the source XML",
        ));
    }
    let (range, replacement, expand) = paragraph(source, index, text)?;
    let original = &source[range.clone()];
    if original == replacement {
        return Ok(());
    }
    let candidate = splice(source, range.start, range.end, &replacement)?;
    let proof = part.checked_range(range, original.as_bytes())?;
    let publication = if expand {
        // An empty producer tag may have spaces before the slash. Keep
        // its exact opening attributes when adding the closing tag.
        XmlSplicePublication::from_source_empty_expansion_candidate_with_limit(
            part,
            proof,
            candidate.as_bytes().to_vec(),
            MAX_CONTENT_REPLACEMENT_BYTES,
        )?
    } else {
        let fragment = if replacement.is_empty() {
            AuthoredXmlFragment::deletion()
        } else if replacement.starts_with('<') {
            AuthoredXmlFragment::markup(replacement.into_bytes())?
        } else {
            AuthoredXmlFragment::text(replacement.into_bytes())?
        };
        let mut publication = XmlSplicePublication::new(part);
        publication.replace(proof, fragment)?;
        publication
    };
    let bytes = replace_content_xml_spliced(package, &candidate, publication)?;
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

fn paragraph(source: &str, index: usize, text: &str) -> Result<(Range<usize>, String, bool)> {
    let offsets = XmlOffsets::new(source);
    let mut reader = NsReader::from_str(source);
    let mut count = 0;
    let mut in_body = false;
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
                in_body = false;
                continue;
            },
            Event::Eof => {
                return Err(Error::InvalidFormat(format!(
                    "Paragraph index {index} out of bounds (found {count} paragraphs)"
                )));
            },
            _ => continue,
        };
        if is_bound(&namespace, OFFICE_NAMESPACE) && element.local_name().as_ref() == b"text" {
            in_body = !empty;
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
            "text:p" | "text:numbered-paragraph" if count != index => count += 1,
            "text:p" if in_body && is_bound(&namespace, TEXT_NAMESPACE) => {
                let end = offsets.position(reader.buffer_position())?;
                let opening = &source[start..end];
                let qualified = xml::tag_name(opening);
                let encoded = encode(qualified, text)?;
                if empty {
                    if text.is_empty() {
                        return Ok((start..end, opening.to_owned(), false));
                    }
                    let open = opening
                        .strip_suffix("/>")
                        .ok_or_else(|| unsupported("invalid empty paragraph"))?;
                    return Ok((start..end, format!("{open}>{encoded}</{qualified}>"), true));
                }
                let range = text_range(&mut reader, offsets, end)?;
                if !encoded.contains('<') || encoded.starts_with('<') {
                    return Ok((range, encoded, false));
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
                return Ok((start..finish, replacement, false));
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

fn encode(qualified: &str, text: &str) -> Result<String> {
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
        if controls.saturating_mul(prefix.len() + 16) > MAX_CONTENT_REPLACEMENT_BYTES {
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
