//! Collect only the parts referenced by the selected Word blocks.
use std::collections::{HashMap, HashSet, VecDeque};

use super::{
    Docx, DocxOwner, Event, LIMIT, PARTS, PackURI, Props, Result, STANDARD, WORD, image_type,
    invalid, root,
};
use crate::{BatchItem, Key};
use base64::Engine;
use litchi_docx::BlockKind;
use litchi_opc::Relationships;

#[derive(Default)]
pub(crate) struct Stories {
    pub(crate) even: bool,
    pub(crate) headers: bool,
    pub(crate) notes: [bool; 3],
    positions: VecDeque<usize>,
    props: Props<'static>,
    bytes: usize,
    media: HashMap<String, String>,
    references: HashSet<String>,
    resources: HashSet<String>,
    pub(crate) drawings: bool,
}

impl Stories {
    /// Only the blocks with an anchor travel with the stories. Positions
    /// count the paragraphs and tables the regular commands will create.
    pub(crate) fn read(
        doc: &Docx,
        number: &mut dyn FnMut(u32) -> i64,
    ) -> Result<Option<Box<Self>>> {
        use super::super::{nav, parts};
        let headers = !parts::stories(doc)?.is_empty();
        let reference = memchr::memmem::Finder::new(b"Reference");
        let drawing = memchr::memmem::Finder::new(b"drawing");
        let pict = memchr::memmem::Finder::new(b"pict");
        let object = memchr::memmem::Finder::new(b"OLEObject");
        let comment = memchr::memmem::Finder::new(b"commentRange");
        let mut stories = Box::<Self>::default();
        let mut index = 1;
        for block in nav::load_body(doc)?.iter() {
            let section = block.kind() == BlockKind::SectionProperties;
            let xml = block.xml_bytes();
            let has_reference = reference.find(xml).is_some();
            let layout = headers
                && if section {
                    stories.headers || has_reference
                } else {
                    memchr::memmem::find(xml, b"sectPr").is_some()
                };
            let marks =
                !section && (has_reference || comment.find(xml).is_some()) && stories.anchors(xml);
            let shape = !section
                && (drawing.find(xml).is_some()
                    || pict.find(xml).is_some()
                    || object.find(xml).is_some())
                && has_object(xml);
            if layout || marks || shape {
                stories.drawings |= shape;
                let key = if section {
                    "section".to_owned()
                } else {
                    format!("block/{index}")
                };
                stories.headers |= layout;
                stories.positions.push_back(block.position().get());
                stories.xml(key, &block.self_contained_xml()?, true, number)?;
            } else if !matches!(block.kind(), BlockKind::Paragraph | BlockKind::Table) {
                continue;
            }
            index += 1;
        }
        if stories.positions.is_empty() {
            return Ok(None);
        }
        if stories.references.len() > super::MAX_PARTS {
            return Err(invalid());
        }
        let parts_count = stories.references.len();
        let topology = match doc.owner() {
            DocxOwner::Source(p) => Some(p.document_topology()?),
            DocxOwner::Eager(_) => None,
        };
        if !stories.resources.is_empty() {
            if let Some(graph) = &topology {
                stories.images(doc, "body", graph.main_document_part()?.rels())?;
            } else if let DocxOwner::Eager(p) = doc.owner() {
                stories.images(doc, "body", p.opc_package().main_document_part()?.rels())?;
            }
            if !stories.resources.is_empty() {
                return Err(invalid());
            }
        }
        for (index, story) in parts::stories(doc)?.iter().enumerate() {
            let entry = story.part();
            let id = entry.relationship_id();
            if !stories.references.remove(id) {
                continue;
            }
            let kind = if entry.role() == litchi_docx::header_footer::Role::Header {
                "header"
            } else {
                "footer"
            };
            let name = PackURI::new(entry.name().to_owned()).map_err(|_| invalid())?;
            let owner = format!("story{id}");
            let xml = parts::story_xml(doc, index)?;
            let key = format!("{kind}/{owner}");
            stories.xml(key, &xml, false, number)?;
            if let Some(graph) = &topology {
                stories.images(doc, &owner, graph.part(&name)?.rels())?;
            } else if let DocxOwner::Eager(p) = doc.owner() {
                stories.images(doc, &owner, p.opc_package().get_part(&name)?.rels())?;
            }
        }
        if stories.notes.contains(&true) {
            use litchi_docx::document::substitute::StoryKind as Kind;
            let wanted = stories.notes;
            let mut missing = wanted;
            let parts = parts::source_or(doc, |p| p.story_parts(), |p| p.story_parts())?;
            for part in parts {
                let i = match part.kind() {
                    Kind::Footnotes => 0,
                    Kind::Endnotes => 1,
                    Kind::Comments => 2,
                    _ => continue,
                };
                if !wanted[i] {
                    continue;
                }
                missing[i] = false;
                let kind = PARTS[i + 2].0;
                let xml = parts::source_or(
                    doc,
                    |p| p.part_xml(part.name()),
                    |p| p.part_xml(part.name()),
                )?
                .ok_or_else(invalid)?;
                let key = format!("{kind}/{kind}");
                stories.xml(key, &xml, false, number)?;
                let name = PackURI::new(part.name().to_owned()).map_err(|_| invalid())?;
                if let Some(graph) = &topology {
                    stories.images(doc, kind, graph.part(&name)?.rels())?;
                } else if let DocxOwner::Eager(p) = doc.owner() {
                    stories.images(doc, kind, p.opc_package().get_part(&name)?.rels())?;
                }
            }
            if missing.contains(&true) {
                return Err(invalid());
            }
        }
        if !stories.references.is_empty()
            || parts_count + stories.notes.iter().filter(|n| **n).count() + stories.media.len()
                > super::MAX_PARTS
        {
            return Err(invalid());
        }
        stories.even = stories.headers
            && parts::source_or(doc, |p| p.preferences(), |p| p.preferences())?
                .flag("evenAndOddHeaders")
                == Some(true);
        Ok(Some(stories))
    }

    fn anchors(&mut self, xml: &[u8]) -> bool {
        let mut read = quick_xml::Reader::from_reader(xml);
        let mut found = false;
        while let Ok(event) = read.read_event() {
            match event {
                Event::Start(tag) | Event::Empty(tag) => {
                    let i = match tag.local_name().as_ref() {
                        b"footnoteReference" => 0,
                        b"endnoteReference" => 1,
                        b"commentRangeStart" | b"commentRangeEnd" | b"commentReference" => 2,
                        _ => continue,
                    };
                    self.notes[i] = true;
                    found = true;
                },
                Event::Eof => break,
                _ => {},
            }
        }
        found
    }

    fn push(&mut self, key: String, value: String) -> Result<()> {
        self.bytes += key.len() + value.len();
        if self.bytes > LIMIT {
            return Err(invalid());
        }
        self.props.push(Key::wire(key), value);
        Ok(())
    }

    fn images(&mut self, doc: &Docx, owner: &str, rels: &Relationships) -> Result<()> {
        let mut ordered: Vec<_> = rels.iter().collect();
        ordered.sort_unstable_by_key(|r| r.r_id());
        for rel in ordered {
            let body = owner == "body";
            if body && !self.resources.remove(rel.r_id()) {
                continue;
            }
            if rel.is_external() {
                return Err(invalid());
            }
            let kind = match rel.reltype().rsplit('/').next() {
                Some("image") => "image",
                Some("package") => "package",
                Some("oleObject") => "ole",
                _ => return Err(invalid()),
            };
            let target = rel.target_partname()?;
            let path = target.as_str();
            let key = if let Some(key) = self.media.get(path) {
                key.clone()
            } else {
                let ext = path
                    .rsplit('.')
                    .next()
                    .ok_or_else(invalid)?
                    .to_ascii_lowercase();
                let dir = if kind == "image" {
                    image_type(&ext).ok_or_else(invalid)?;
                    "media"
                } else {
                    if !super::ObjectContent::accepts_extension(&ext) {
                        return Err(invalid());
                    }
                    "embeddings"
                };
                let key = format!("{dir}/{}.{ext}", self.media.len() + 1);
                let bytes = super::super::parts::source_or(
                    doc,
                    |p| p.part_xml(path),
                    |p| p.part_xml(path),
                )?
                .ok_or_else(invalid)?;
                if bytes.len() > LIMIT {
                    return Err(invalid());
                }
                let data = if kind == "image" {
                    STANDARD.encode(&*bytes)
                } else {
                    let ct = match doc.owner() {
                        DocxOwner::Eager(p) => {
                            p.opc_package().get_part(&target)?.content_type().to_owned()
                        },
                        DocxOwner::Source(p) => p
                            .document_topology()?
                            .part(&target)?
                            .content_type()
                            .to_owned(),
                    };
                    if !super::ObjectContent::accepts_content_type(&ct) {
                        return Err(invalid());
                    }
                    let mut data = format!("data:{ct};base64,");
                    STANDARD.encode_string(&*bytes, &mut data);
                    data
                };
                self.push(key.clone(), data)?;
                self.media.insert(path.to_owned(), key.clone());
                key
            };
            let id = rel.r_id();
            if !litchi_ooxml_common::xml_name::is_ncname(id) {
                return Err(invalid());
            }
            let prefix = if body { "story" } else { "" };
            self.push(format!("{kind}/{owner}/{prefix}{id}"), key)?;
        }
        Ok(())
    }

    /// Keep relationship IDs local to a story. Main-part IDs need their
    /// own prefix to avoid the relationships of the created document.
    fn xml(
        &mut self,
        key: String,
        bytes: &[u8],
        main: bool,
        number: &mut dyn FnMut(u32) -> i64,
    ) -> Result<()> {
        if bytes.len() > LIMIT {
            return Err(invalid());
        }
        let xml = std::str::from_utf8(bytes).map_err(|_| invalid())?;
        let xml = xml
            .replace("http://purl.oclc.org/ooxml/wordprocessingml/main", WORD)
            .replace(
                "http://purl.oclc.org/ooxml/officeDocument/relationships",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            );
        let name = root(&xml)?;
        if main && !matches!(name.as_str(), "sectPr" | "p" | "tbl" | "sdt") {
            return Err(invalid());
        }
        if !main && !PARTS.iter().any(|p| key.starts_with(p.0) && name == p.1) {
            return Err(invalid());
        }
        let mut reader = quick_xml::Reader::from_str(&xml);
        let mut rewritten = String::new();
        let mut copied = 0;
        loop {
            match reader.read_event().map_err(|_| invalid())? {
                Event::Start(tag) | Event::Empty(tag) => {
                    let is_number = tag.local_name().as_ref() == b"numId";
                    if !is_number && !main {
                        continue;
                    }
                    for a in tag.attributes() {
                        let a = a.map_err(|_| invalid())?;
                        let replacement = if is_number && a.key.local_name().as_ref() == b"val" {
                            let id = std::str::from_utf8(&a.value)
                                .ok()
                                .and_then(|s| s.parse().ok())
                                .ok_or_else(invalid)?;
                            if id == 0 {
                                continue;
                            }
                            number(id).to_string()
                        } else if main
                            && matches!(
                                a.key.as_ref(),
                                b"r:id" | b"r:embed" | b"r:link" | b"o:relid"
                            )
                        {
                            let id = std::str::from_utf8(&a.value).map_err(|_| invalid())?;
                            if !litchi_ooxml_common::xml_name::is_ncname(id) {
                                return Err(invalid());
                            }
                            if matches!(
                                tag.local_name().as_ref(),
                                b"headerReference" | b"footerReference"
                            ) {
                                self.references.insert(id.to_owned());
                            } else {
                                self.resources.insert(id.to_owned());
                            }
                            format!("story{id}")
                        } else {
                            continue;
                        };
                        let start = a.value.as_ptr() as usize - xml.as_ptr() as usize;
                        rewritten.push_str(&xml[copied..start]);
                        rewritten.push_str(&replacement);
                        copied = start + a.value.len();
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
        if copied == 0 {
            return self.push(key, xml);
        }
        rewritten.push_str(&xml[copied..]);
        self.push(key, rewritten)
    }

    pub(crate) fn take(&mut self, position: usize) -> bool {
        self.positions
            .pop_front_if(|next| *next == position)
            .is_some()
    }

    pub(crate) fn item(self) -> BatchItem<'static> {
        let mut item = BatchItem::new("import");
        item.path = Some("/".into());
        item.kind = Some("wordStories".into());
        item.props = Some(self.props);
        item
    }
}

fn has_object(xml: &[u8]) -> bool {
    let mut reader = quick_xml::Reader::from_reader(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(tag) | Event::Empty(tag))
                if matches!(
                    tag.local_name().as_ref(),
                    b"OLEObject" | b"txbxContent" | b"wsp" | b"shape" | b"blip" | b"imagedata"
                ) =>
            {
                return true;
            },
            Ok(Event::Eof) | Err(_) => return false,
            _ => {},
        }
    }
}
