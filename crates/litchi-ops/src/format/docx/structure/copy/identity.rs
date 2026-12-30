//! Reserve identifiers once for an uninterrupted sequence of copies. A
//! failed command drops its private cursor along with the unpublished edit.
use super::{Docx, Ids, Kind, Result, refusal};
use crate::format::docx::marks::source_or;
use litchi_docx::paragraph::extensions::WORD_2010_NAMESPACE;
use litchi_ooxml_common::{mce::InScopeNamespaces, xml::attributes::BytesStartExt as _};
use quick_xml::{
    events::Event,
    name::{Namespace, PrefixDeclaration, ResolveResult},
    reader::NsReader,
};
use std::{collections::HashSet, sync::Arc};

const DRAWING: &[u8] = b"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
const VML: &[u8] = b"urn:schemas-microsoft-com:vml";
const OFFICE: &[u8] = b"urn:schemas-microsoft-com:office:office";
const REL: &[u8] = b"http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL: &[u8] = b"http://purl.oclc.org/ooxml/officeDocument/relationships";

#[derive(Clone, Default)]
pub(in crate::format::docx) struct Reserved {
    used: Arc<HashSet<u32>>,
    next: u32,
}

impl Reserved {
    fn read(&mut self, xml: &[u8]) -> Result<()> {
        let used = Arc::make_mut(&mut self.used);
        let mut reader = quick_xml::Reader::from_reader(xml);
        loop {
            let tag = match reader.read_event().map_err(litchi_docx::Error::from)? {
                Event::Start(tag) | Event::Empty(tag) => tag,
                Event::Eof => return Ok(()),
                _ => continue,
            };
            for attr in tag.checked_attributes() {
                let a = attr.map_err(|e| litchi_docx::Error::Xml(e.to_string()))?;
                let key = a.key.local_name();
                let hex = match key.as_ref() {
                    b"paraId" | b"textId" | b"anchorId" | b"editId" | b"durableId" => true,
                    b"id" | b"ObjectID" | b"spid" | b"ShapeID" => false,
                    _ => continue,
                };
                let value = a
                    .decoded_and_normalized_value(
                        quick_xml::XmlVersion::Explicit1_0,
                        reader.decoder(),
                    )
                    .map_err(litchi_docx::Error::from)?;
                let value = value
                    .trim()
                    .trim_start_matches("_x0000_i")
                    .trim_start_matches("_x0000_s")
                    .trim_start_matches('_');
                if let Ok(n) = u32::from_str_radix(value, if hex { 16 } else { 10 }) {
                    used.insert(n);
                }
            }
        }
    }

    pub(super) fn take(&mut self) -> Result<u32> {
        while self.next < i32::MAX as u32 {
            self.next += 1;
            if !self.used.contains(&self.next) {
                return Ok(self.next);
            }
        }
        Err(refusal("no available Word identifier"))
    }
}

#[derive(Default)]
pub(super) struct Copy {
    pub(super) ids: Option<Reserved>,
    pub(super) control: Option<i32>,
    pub(super) graph: Option<litchi_docx::opc::Edit>,
    pub(super) bytes: usize,
}

impl Copy {
    fn reserve(&mut self, doc: &Docx, xml: &[u8]) -> Result<&mut Reserved> {
        if self.ids.is_none() {
            let mut ids = Reserved::default();
            if let Some(known) = doc.parts().copy_ids.get() {
                ids = known.clone();
            } else {
                ids.read(xml)?;
                for part in source_or(doc, |p| p.story_parts(), |p| p.story_parts())? {
                    if let Some(bytes) = source_or(
                        doc,
                        |p| p.part_xml(part.name()),
                        |p| p.part_xml(part.name()),
                    )? {
                        ids.read(&bytes)?;
                    }
                }
            }
            self.ids = Some(ids);
        }
        self.ids
            .as_mut()
            .ok_or_else(|| refusal("missing identifier inventory"))
    }

    pub(super) fn duplicate(
        &mut self,
        doc: &Docx,
        xml: &[u8],
        source: &[u8],
        scope: &InScopeNamespaces,
        word: &str,
        kind: Kind,
    ) -> Result<Vec<u8>> {
        let mut reader = NsReader::from_reader(source);
        for (prefix, uri) in scope.iter() {
            let p = if prefix.is_empty() {
                PrefixDeclaration::Default
            } else {
                PrefixDeclaration::Named(prefix)
            };
            reader
                .resolver_mut()
                .add(p, Namespace(uri))
                .map_err(|_| refusal("invalid namespace on the copied element"))?;
        }
        let mut copy = Vec::with_capacity(source.len());
        let mut from = 0;
        let mut shapes = std::collections::HashMap::new();
        // A choice and its fallback are representations of the same object.
        let mut alternate = 0;
        let mut paired = std::collections::HashMap::<String, String>::new();
        let mut tables = 0;
        let mut notes = super::notes::Notes::default();
        loop {
            let tag = match reader.read_event().map_err(litchi_docx::Error::from)? {
                Event::Start(t) => {
                    if t.local_name().as_ref() == b"AlternateContent" {
                        alternate += 1;
                    }
                    if t.local_name().as_ref() == b"tbl" {
                        tables += 1;
                    }
                    t
                },
                Event::Empty(t) => t,
                Event::End(e) => {
                    if e.local_name().as_ref() == b"AlternateContent" {
                        alternate -= 1;
                        if alternate == 0 {
                            paired.clear();
                        }
                    }
                    if e.local_name().as_ref() == b"tbl" {
                        tables -= 1;
                    }
                    continue;
                },
                Event::Eof => break,
                _ => continue,
            };
            let (ns, local) = reader.resolver().resolve_element(tag.name());
            let uri = match ns {
                ResolveResult::Bound(n) => n.into_inner(),
                _ => b"",
            };
            let name = local.as_ref();
            let is_word = uri == word.as_bytes();
            if is_word {
                match name {
                    b"sectPr" | b"fldChar" | b"dataBinding" => {
                        return Err(refusal(
                            "choose content without section breaks, complex fields or data bindings",
                        ));
                    },
                    b"vMerge" if kind == Kind::Row && tables == 0 => {
                        return Err(refusal(
                            "copy the entire table to keep vertically merged rows together",
                        ));
                    },
                    _ => {},
                }
            }
            for attr in tag.checked_attributes() {
                let attr = attr.map_err(|e| litchi_docx::Error::Xml(e.to_string()))?;
                let (ns, key) = reader.resolver().resolve_attribute(attr.key);
                let attr_uri = match ns {
                    ResolveResult::Bound(n) => n.into_inner(),
                    _ => b"",
                };
                let key = key.as_ref();
                let value = || {
                    attr.decoded_and_normalized_value(
                        quick_xml::XmlVersion::Explicit1_0,
                        reader.decoder(),
                    )
                    .map_err(litchi_docx::Error::from)
                };
                let pair = if alternate == 0 {
                    None
                } else {
                    let role = match (attr_uri, key) {
                        (REL | STRICT_REL, b"id") if name != b"imagedata" => Some("rel"),
                        (b"", b"id")
                            if name == b"docPr" && uri.ends_with(b"/wordprocessingDrawing") =>
                        {
                            Some("drawing")
                        },
                        (ns, b"paraId" | b"textId")
                            if is_word
                                && matches!(name, b"p" | b"tr")
                                && ns == WORD_2010_NAMESPACE.as_bytes() =>
                        {
                            Some(if key == b"textId" {
                                "text"
                            } else {
                                "paragraph"
                            })
                        },
                        (ns, b"anchorId")
                            if ns == DRAWING || ns == WORD_2010_NAMESPACE.as_bytes() =>
                        {
                            Some("anchor")
                        },
                        (ns, b"editId")
                            if ns == DRAWING || ns == WORD_2010_NAMESPACE.as_bytes() =>
                        {
                            Some("edit")
                        },
                        (ns, b"val") if is_word && name == b"id" && ns == word.as_bytes() => {
                            Some("control")
                        },
                        _ => None,
                    };
                    match role {
                        Some(r) => Some(format!("{r}:{}", value()?)),
                        None => None,
                    }
                };
                let text = if let Some(previous) = pair.as_ref().and_then(|p| paired.get(p)) {
                    previous.clone()
                } else {
                    let text = match (attr_uri, key) {
                        (ns, b"id") if is_word && ns == word.as_bytes() => {
                            notes.reference(name, &value()?, self.reserve(doc, xml)?)?
                        },
                        (ns, b"val") if is_word && name == b"id" && ns == word.as_bytes() => {
                            let id = Ids::after(doc, xml, self.control.unwrap_or_default())?;
                            self.control = Some(id);
                            id.to_string()
                        },
                        (ns, b"paraId" | b"textId")
                            if is_word
                                && matches!(name, b"p" | b"tr")
                                && ns == WORD_2010_NAMESPACE.as_bytes() =>
                        {
                            format!("{:08x}", self.reserve(doc, xml)?.take()?)
                        },
                        (ns, b"anchorId" | b"editId")
                            if ns == DRAWING || ns == WORD_2010_NAMESPACE.as_bytes() =>
                        {
                            format!("{:08X}", self.reserve(doc, xml)?.take()?)
                        },
                        (b"", b"id")
                            if name == b"docPr" && uri.ends_with(b"/wordprocessingDrawing") =>
                        {
                            self.reserve(doc, xml)?.take()?.to_string()
                        },
                        (b"", b"id" | b"ShapeID" | b"ObjectID") | (OFFICE, b"spid")
                            if (uri == VML && name != b"shapetype")
                                || (uri == OFFICE && name == b"OLEObject") =>
                        {
                            let old = value()?;
                            if let Some(v) = shapes.get(old.as_ref()) {
                                String::clone(v)
                            } else {
                                let prefix = if key == b"ObjectID" {
                                    "_"
                                } else if old.starts_with("_x0000_s") {
                                    "_x0000_s"
                                } else {
                                    "_x0000_i"
                                };
                                let ids = self.reserve(doc, xml)?;
                                ids.next = ids.next.max(1024);
                                let fresh = format!("{prefix}{}", ids.take()?);
                                shapes.insert(old.into_owned(), fresh.clone());
                                fresh
                            }
                        },
                        (REL | STRICT_REL, b"embed" | b"link") => continue,
                        (REL | STRICT_REL, b"id") if name == b"imagedata" => continue,
                        (REL | STRICT_REL, b"id") => {
                            let owner = doc.property_package()?;
                            let edit = self.graph.get_or_insert_with(|| owner.edit_opc());
                            owner.copy_main_relationship(edit.package_mut(), &value()?)?
                        },
                        (REL | STRICT_REL, _) => {
                            return Err(refusal(
                                "copy this linked drawing in Word to preserve its related parts",
                            ));
                        },
                        _ => continue,
                    };
                    if let Some(pair) = pair {
                        paired.insert(pair, text.clone());
                    }
                    text
                };
                let start = (attr.value.as_ptr() as usize)
                    .checked_sub(source.as_ptr() as usize)
                    .filter(|p| (from..source.len()).contains(p))
                    .ok_or_else(|| refusal("cannot locate the copied identifier"))?;
                copy.extend_from_slice(&source[from..start]);
                copy.extend_from_slice(text.as_bytes());
                from = start + attr.value.len();
            }
        }
        copy.extend_from_slice(&source[from..]);
        notes.apply(doc, self)?;
        Ok(copy)
    }
}
