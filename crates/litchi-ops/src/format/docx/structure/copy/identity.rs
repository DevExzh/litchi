//! Reserve Word identities against the original story before inserting a copy.
use super::{Docx, Ids, Kind, Result, refusal};
use crate::format::docx::marks::source_or;
use litchi_docx::paragraph::extensions::{Id, WORD_2010_NAMESPACE};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{events::Event, name::ResolveResult, reader::NsReader};
use std::{collections::HashSet, ops::Range};

impl Docx {
    pub(super) fn duplicate(
        &self,
        xml: &[u8],
        span: Range<usize>,
        word: &str,
        kind: Kind,
        control: &mut Option<i32>,
    ) -> Result<Vec<u8>> {
        let mut used = HashSet::new();
        let mut replacements = Vec::new();
        let mut scan = |xml: &[u8], span: Range<usize>| -> Result<()> {
            let mut reader = NsReader::from_reader(xml);
            let origin = litchi_core::xml::ReaderOrigin::of(xml);
            loop {
                let at = origin
                    .offset(reader.buffer_position())
                    .ok_or_else(|| refusal("invalid XML offset"))?;
                let tag = match reader.read_event().map_err(litchi_docx::Error::from)? {
                    Event::Start(tag) | Event::Empty(tag) => tag,
                    Event::Eof => break,
                    _ => continue,
                };
                let (ns, name) = reader.resolver().resolve_element(tag.name());
                let inside = span.contains(&at);
                let is_word =
                    matches!(ns, ResolveResult::Bound(ns) if ns.as_ref() == word.as_bytes());
                if inside && is_word {
                    match name.as_ref() {
                        b"drawing" | b"pict" | b"object" => {
                            return Err(refusal(
                                "copy the embedded drawing or object separately in Word",
                            ));
                        },
                        b"sectPr" | b"fldChar" | b"dataBinding" => {
                            return Err(refusal(
                                "choose content without section breaks, complex fields or data bindings",
                            ));
                        },
                        b"vMerge" if kind == Kind::Row => {
                            return Err(refusal(
                                "copy the entire table to keep vertically merged rows together",
                            ));
                        },
                        _ => {},
                    }
                }
                if !inside && (!is_word || !matches!(name.as_ref(), b"p" | b"tr")) {
                    continue;
                }
                for attr in tag.checked_attributes() {
                    let attr = attr.map_err(|e| litchi_docx::Error::Xml(e.to_string()))?;
                    let (ns, key) = reader.resolver().resolve_attribute(attr.key);
                    let ResolveResult::Bound(uri) = ns else {
                        continue;
                    };
                    let paragraph = is_word
                        && matches!(name.as_ref(), b"p" | b"tr")
                        && uri.as_ref() == WORD_2010_NAMESPACE.as_bytes()
                        && matches!(key.as_ref(), b"paraId" | b"textId");
                    if paragraph {
                        let value = attr
                            .decoded_and_normalized_value(
                                quick_xml::XmlVersion::Explicit1_0,
                                reader.decoder(),
                            )
                            .map_err(litchi_docx::Error::from)?;
                        used.insert(Id::parse(&value)?);
                        if !inside {
                            continue;
                        }
                    } else if inside && is_word && uri.as_ref() == word.as_bytes() {
                        if key.as_ref() == b"id" {
                            return Err(refusal(
                                "copy content with ranges, notes or revision identifiers in Word",
                            ));
                        }
                        if name.as_ref() != b"id" || key.as_ref() != b"val" {
                            continue;
                        }
                        if control.is_some() {
                            return Err(refusal("copy one content control at a time"));
                        }
                        *control = Some(Ids::next(self, xml)?);
                    } else {
                        continue;
                    }
                    let start = (attr.value.as_ptr() as usize)
                        .checked_sub(xml.as_ptr() as usize)
                        .filter(|p| span.contains(p))
                        .ok_or_else(|| refusal("cannot locate the copied identifier"))?;
                    replacements.push((start..start + attr.value.len(), paragraph));
                }
            }
            Ok(())
        };
        scan(xml, span.clone())?;
        if memchr::memmem::find(&xml[span.clone()], b"paraId").is_some() {
            for part in source_or(self, |p| p.story_parts(), |p| p.story_parts())? {
                if let Some(bytes) = source_or(
                    self,
                    |p| p.part_xml(part.name()),
                    |p| p.part_xml(part.name()),
                )? && memchr::memmem::find(&bytes, b"paraId").is_some()
                {
                    scan(&bytes, 0..0)?;
                }
            }
        }
        let mut ids = (1..).map_while(Id::new).filter(|n| !used.contains(n));
        let mut copy = Vec::with_capacity(span.len());
        let mut from = span.start;
        for (range, paragraph) in replacements {
            copy.extend_from_slice(&xml[from..range.start]);
            let value = if paragraph {
                ids.next()
                    .ok_or_else(|| refusal("no available paragraph identifier"))?
                    .to_string()
            } else {
                control
                    .ok_or_else(|| refusal("missing control identifier"))?
                    .to_string()
            };
            copy.extend_from_slice(value.as_bytes());
            from = range.end;
        }
        copy.extend_from_slice(&xml[from..span.end]);
        Ok(copy)
    }
}
