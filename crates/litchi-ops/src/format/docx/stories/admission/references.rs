//! A reference and its definition share one typed name within their
//! owner. The order of the keys and the order of uses do not matter.
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use std::collections::HashMap;

use quick_xml::events::Event;
use quick_xml::name::ResolveResult;

use super::super::WORD;
use super::{Result, error, ncname};

const REL: &[u8] = b"http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ART: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_ART: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/main";
const VML: &[u8] = b"urn:schemas-microsoft-com:vml";
const OFFICE: &[u8] = b"urn:schemas-microsoft-com:office:office";
const SVG: &[u8] = b"http://schemas.microsoft.com/office/drawing/2016/SVG/main";
const DEFINED: u8 = 1;
const USED: u8 = 2;

#[derive(Default)]
pub(super) struct Graph<'a>(HashMap<String, (&'a str, u8)>);

impl<'a> Graph<'a> {
    fn mark(&mut self, key: &'a str, name: String, flag: u8) -> Result<()> {
        let state = self.0.entry(name).or_insert((key, 0));
        if flag == DEFINED && state.1 & DEFINED != 0 {
            return Err(error(key, "duplicate story definition"));
        }
        state.1 |= flag;
        Ok(())
    }

    pub(super) fn define(&mut self, key: &'a str, kind: &str, id: &str) -> Result<()> {
        let name = if matches!(kind, "ole" | "package") {
            format!("object/{id}")
        } else {
            key.to_owned()
        };
        self.mark(key, name, DEFINED)
    }

    pub(super) fn payload(&mut self, key: &'a str, target: &str) -> Result<()> {
        self.mark(key, target.to_owned(), USED)
    }

    pub(super) fn finish(self) -> Result<()> {
        let mut unused = None;
        for (key, state) in self.0.into_values() {
            match state {
                USED => return Err(error(key, "unresolved or mistyped story reference")),
                DEFINED => unused = Some(key),
                _ => {},
            }
        }
        if let Some(key) = unused {
            return Err(error(key, "unused story part or relationship"));
        }
        Ok(())
    }

    pub(super) fn scan(&mut self, key: &'a str, owner: &str, kind: &str, xml: &str) -> Result<()> {
        let bad = || error(key, "invalid XML story reference");
        let mut reader = quick_xml::reader::NsReader::from_str(xml);
        let mut instruction = false;
        let mut first = true;
        let mut entries = 0;
        let mut depth = 0usize;
        loop {
            let event = reader.read_event().map_err(|_| bad())?;
            let tag = match &event {
                Event::Start(t) | Event::Empty(t) => t,
                Event::Text(text) if instruction && first => {
                    let code = std::str::from_utf8(text).map_err(|_| bad())?.trim();
                    if !code.is_empty() {
                        if !field(code) {
                            return Err(bad());
                        }
                        first = false;
                    }
                    continue;
                },
                Event::GeneralRef(_) | Event::CData(_) if instruction && first => return Err(bad()),
                Event::End(_) => {
                    instruction = false;
                    depth -= 1;
                    continue;
                },
                Event::Eof => break,
                _ => continue,
            };
            let (ResolveResult::Bound(uri), local) = reader.resolver().resolve_element(tag.name())
            else {
                return Err(bad());
            };
            let word = uri.as_ref() == WORD.as_bytes();
            let name = local.as_ref();
            if !word && !drawing(uri.as_ref()) {
                return Err(bad());
            }
            instruction = word && name == b"instrText" && matches!(event, Event::Start(_));
            let mut bookmark = None;
            let mut rid = None;
            let mut id = None;
            let mut separator = false;
            let mut anchor = false;
            for attr in tag.checked_attributes() {
                let a = attr.map_err(|_| bad())?;
                let (ns, attr) = reader.resolver().resolve_attribute(a.key);
                if matches!(ns,ResolveResult::Bound(n) if n.as_ref()==REL || n.as_ref()==OFFICE && attr.as_ref()==b"relid")
                {
                    if rid.is_some() {
                        return Err(bad());
                    }
                    let text = std::str::from_utf8(&a.value).map_err(|_| bad())?;
                    if !ncname(text) {
                        return Err(bad());
                    }
                    rid = Some((attr.as_ref().to_vec(), text.to_owned()));
                } else if word
                    && matches!(ns,ResolveResult::Bound(n) if n.as_ref()==WORD.as_bytes())
                {
                    match attr.as_ref() {
                        b"id" => {
                            id = std::str::from_utf8(&a.value)
                                .ok()
                                .and_then(|s| s.parse::<i64>().ok())
                        },
                        b"type" => {
                            separator = matches!(
                                &*a.value,
                                b"separator" | b"continuationSeparator" | b"continuationNotice"
                            )
                        },
                        b"instr" if !field(std::str::from_utf8(&a.value).map_err(|_| bad())?) => {
                            return Err(bad());
                        },
                        b"fldCharType" if a.value.as_ref() == b"begin" => first = true,
                        b"name" if name == b"bookmarkStart" => {
                            bookmark = Some(String::from_utf8_lossy(&a.value).to_lowercase())
                        },
                        b"anchor" => anchor = !a.value.is_empty(),
                        _ => {},
                    }
                } else if matches!(attr.as_ref(), b"src" | b"href" | b"altdoc")
                    && !a.value.starts_with(b"#")
                {
                    return Err(bad());
                }
            }
            if word {
                if name == b"bookmarkStart" {
                    for name in [
                        format!("bookmark/{owner}/{}", id.ok_or_else(bad)?),
                        format!("name/{owner}/{}", bookmark.ok_or_else(bad)?),
                    ] {
                        if self.0.insert(name, (key, DEFINED | USED)).is_some() {
                            return Err(bad());
                        }
                    }
                }
                let note = match name {
                    b"footnote" | b"footnoteReference" => Some("footnotes"),
                    b"endnote" | b"endnoteReference" => Some("endnotes"),
                    b"comment" | b"commentReference" | b"commentRangeStart"
                    | b"commentRangeEnd" => Some("comments"),
                    b"headerReference" | b"footerReference" | b"hyperlink"
                        if rid.is_none() && !(name == b"hyperlink" && anchor) =>
                    {
                        return Err(bad());
                    },
                    b"altChunk" | b"control" | b"subDoc" | b"document" | b"body"
                    | b"entryMacro" | b"exitMacro" => return Err(bad()),
                    _ => None,
                };
                if let Some(note) = note {
                    let id = id.ok_or_else(bad)?;
                    if matches!(name, b"footnote" | b"endnote" | b"comment") {
                        if depth != 1 || note != kind {
                            return Err(bad());
                        }
                        if !separator || note == "comments" {
                            entries += 1;
                            self.mark(key, format!("{note}:{id}"), DEFINED)?;
                        }
                    } else {
                        if owner != "body" {
                            return Err(bad());
                        }
                        self.mark(key, format!("{note}:{id}"), USED)?;
                    }
                }
            }
            if let Some((attr, id)) = rid {
                let edge = match (uri.as_ref(), name, attr.as_slice()) {
                    (_, b"headerReference", b"id") if word && owner == "body" => {
                        format!("header/{id}")
                    },
                    (_, b"footerReference", b"id") if word && owner == "body" => {
                        format!("footer/{id}")
                    },
                    (_, b"hyperlink", b"id") if word => format!("link/{owner}/{id}"),
                    (ART | STRICT_ART, b"hlinkClick" | b"hlinkHover", b"id") => {
                        format!("link/{owner}/{id}")
                    },
                    (ART | STRICT_ART, b"blip", b"embed")
                    | (SVG, b"svgBlip", b"embed")
                    | (VML, b"imagedata" | b"fill", b"id" | b"relid") => {
                        format!("image/{owner}/{id}")
                    },
                    (OFFICE, b"OLEObject", b"id") => format!("object/{owner}/{id}"),
                    _ => return Err(bad()),
                };
                self.mark(key, edge, USED)?;
            } else if matches!(
                (uri.as_ref(), name),
                (OFFICE, b"OLEObject")
                    | (ART | STRICT_ART, b"blip")
                    | (SVG, b"svgBlip")
                    | (VML, b"imagedata")
            ) {
                return Err(bad());
            }
            depth += usize::from(matches!(event, Event::Start(_)));
        }
        if entries == 0 && matches!(kind, "footnotes" | "endnotes" | "comments") {
            return Err(error(key, "unused story part"));
        }
        Ok(())
    }
}

fn drawing(uri: &[u8]) -> bool {
    matches!(
        uri,
        VML | OFFICE
            | b"urn:schemas-microsoft-com:office:word"
            | b"http://schemas.openxmlformats.org/markup-compatibility/2006"
            | b"http://schemas.openxmlformats.org/officeDocument/2006/math"
    ) || uri.starts_with(b"http://schemas.openxmlformats.org/drawingml/2006/")
        || uri.starts_with(b"http://purl.oclc.org/ooxml/drawingml/")
        || uri.starts_with(b"http://schemas.microsoft.com/office/word/")
        || uri.starts_with(b"http://schemas.microsoft.com/office/drawing/")
}

// External links have explicit, checked relationship targets. Field codes
// are limited to document data and formatting, never file or macro calls.
fn field(code: &str) -> bool {
    let Some(word) = code.split_whitespace().next() else {
        return false;
    };
    match crate::format::field_code::field_word(word) {
        Some("HYPERLINK") => false,
        Some(_) => true,
        None => matches!(
            word.to_ascii_uppercase().as_str(),
            "TOC"
                | "LISTNUM"
                | "CITATION"
                | "BIBLIOGRAPHY"
                | "FORMTEXT"
                | "FORMCHECKBOX"
                | "FORMDROPDOWN"
                | "XE"
                | "MERGEREC"
                | "MERGESEQ"
                | "="
        ),
    }
}
