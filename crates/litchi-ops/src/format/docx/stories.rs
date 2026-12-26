//! Word stories and the blocks that anchor them form one graph. Import
//! them together, after the ordinary paragraph, table and list commands.
//! Only the template's final section may be replaced. Every other block,
//! part and relationship is an insertion.
use std::sync::Arc;

use base64::{Engine, engine::general_purpose::STANDARD};
use litchi_docx::document::ObjectContent;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{BlobPart, OpcPackage, PackURI, TargetMode};
use quick_xml::events::Event;

use super::{Docx, DocxOwner, write::Commit};
use crate::{Code, Error, Props, Result};

mod capture;
pub(crate) use capture::{Stories, losses};

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
pub(crate) const LIMIT: usize = 4 * 1024 * 1024;
// Each OPC addition checks its name against existing names. Bound that
// work independently of the number of anchors or references to a picture.
const MAX_PARTS: usize = 128;

// Batch key, XML root, content type and relationship type.
static PARTS: &[(&str, &str, &str, &str)] = &[
    ("header", "hdr", ct::WML_HEADER, rt::HEADER),
    ("footer", "ftr", ct::WML_FOOTER, rt::FOOTER),
    ("footnotes", "footnotes", ct::WML_FOOTNOTES, rt::FOOTNOTES),
    ("endnotes", "endnotes", ct::WML_ENDNOTES, rt::ENDNOTES),
    ("comments", "comments", ct::WML_COMMENTS, rt::COMMENTS),
];

#[cold]
#[inline(never)]
fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid DOCX story or story reference")
}

/// The same bounded grammar and part rules apply on capture and import.
fn root(xml: &str) -> Result<String> {
    use quick_xml::name::ResolveResult;
    litchi_opc::validate_source_xml_bytes(
        &part("document.xml")?,
        xml.as_bytes(),
        Default::default(),
    )
    .map_err(|_| invalid())?;
    let mut reader = quick_xml::reader::NsReader::from_str(xml);
    loop {
        match reader.read_event().map_err(|_| invalid())? {
            Event::Start(tag) | Event::Empty(tag) => {
                let (ns, name) = reader.resolver().resolve_element(tag.name());
                if matches!(ns, ResolveResult::Bound(uri) if uri.as_ref() == WORD.as_bytes() || uri.as_ref() == b"http://purl.oclc.org/ooxml/wordprocessingml/main")
                {
                    return Ok(String::from_utf8_lossy(name.as_ref()).into_owned());
                }
                return Err(invalid());
            },
            Event::Eof => return Err(invalid()),
            _ => {},
        }
    }
}

fn block_root(tag: &str) -> bool {
    matches!(
        tag,
        "p" | "tbl"
            | "sdt"
            | "bookmarkStart"
            | "bookmarkEnd"
            | "commentRangeStart"
            | "commentRangeEnd"
    )
}

fn image_type(ext: &str) -> Option<&'static str> {
    Some(match ext {
        "png" => "image/png",
        "jpg" | "jpeg" => "image/jpeg",
        "gif" => "image/gif",
        "emf" => "image/x-emf",
        "wmf" => "image/x-wmf",
        "bmp" => "image/bmp",
        "svg" => "image/svg+xml",
        "tif" | "tiff" => "image/tiff",
        _ => return None,
    })
}

fn part(name: &str) -> Result<PackURI> {
    PackURI::new(format!("/word/{name}")).map_err(|_| invalid())
}

#[inline(never)]
fn relate(opc: &mut OpcPackage, owner: &PackURI, kind: &str, target: &str, id: &str) -> Result<()> {
    opc.get_part_mut(owner)?.rels_mut().try_add_relationship(
        kind.to_owned(),
        target.to_owned(),
        id.to_owned(),
        TargetMode::Internal,
    )?;
    Ok(())
}

impl Docx {
    pub(crate) fn import_stories(
        &self,
        props: &Props<'_>,
        lists: &std::collections::HashMap<i64, i64>,
    ) -> Result<Commit> {
        self.edit_policy()?;
        let package = match self.owner() {
            DocxOwner::Eager(p) => p.clone(),
            DocxOwner::Source(p) => self.promoted(p)?,
        };
        package.check_document_edit_policy()?;
        if !package.story_parts()?.is_empty() {
            return Err(Error::new(
                Code::InvalidValue,
                "the staged DOCX already contains stories",
            ));
        }
        let mut edit = package.edit_opc();
        let opc = edit.package_mut();
        let main = opc.main_document_part()?;
        let before = main.blob_arc();
        let document = main.partname().clone();
        let mut remapped;
        let props = if lists.is_empty() {
            props
        } else {
            remapped = props.clone();
            let mut result = Ok(());
            remapped.retain(&mut |key, value| {
                if result.is_ok()
                    && let Some(xml) = value.as_text().filter(|s| s.starts_with('<'))
                {
                    match renumber(xml, lists) {
                        Ok(Some(s)) => *value = s.into(),
                        Ok(None) => {},
                        Err(e) => result = Err(e.with_property_wire(key)),
                    }
                }
                true
            });
            result?;
            &remapped
        };
        let mut names = Vec::new();
        let mut seen = std::collections::HashSet::new();
        let mut blocks = Vec::new();
        let mut section = None;
        let mut bytes = 0;
        let mut parts = 0;
        for (key, value) in props.iter() {
            let key = key.as_str();
            let value = value.as_text().ok_or_else(invalid)?;
            bytes += key.len() + value.len();
            if bytes > LIMIT || !seen.insert(key) {
                return Err(invalid());
            }
            let (kind, id) = key.split_once('/').unwrap_or((key, ""));
            parts += usize::from(!matches!(
                kind,
                "block" | "section" | "image" | "ole" | "package" | "link"
            ));
            if parts > MAX_PARTS {
                return Err(invalid());
            }
            match kind {
                "block" | "section" => {
                    if !value.starts_with('<') || value.starts_with("<?") {
                        return Err(invalid());
                    }
                    let tag = root(value)?;
                    if key == "section" && tag == "sectPr" {
                        section = Some(value);
                    } else if kind == "block" && block_root(&tag) {
                        let index = id
                            .parse::<usize>()
                            .ok()
                            .and_then(|n| n.checked_sub(1))
                            .filter(|&i| {
                                i < props.len()
                                    + crate::transaction::SemanticLimits::default().max_operations()
                            })
                            .ok_or_else(|| invalid().with_property_wire(key))?;
                        if index >= blocks.len() {
                            blocks.resize(index + 1, None);
                        }
                        if blocks[index].replace((key, value)).is_some() {
                            return Err(invalid().with_property_wire(key));
                        }
                    } else {
                        return Err(invalid());
                    }
                },
                "media" | "embeddings" => {
                    let (n, ext) = id.split_once('.').ok_or_else(invalid)?;
                    let (ct, value) = if kind == "media" {
                        (image_type(ext).ok_or_else(invalid)?, value)
                    } else {
                        let (ct, data) = value
                            .strip_prefix("data:")
                            .and_then(|s| s.split_once(";base64,"))
                            .ok_or_else(invalid)?;
                        if !ObjectContent::accepts_content_type(ct)
                            || !ObjectContent::accepts_extension(ext)
                        {
                            return Err(invalid());
                        }
                        (ct, data)
                    };
                    let _: u32 = n.parse().map_err(|_| invalid())?;
                    let data = STANDARD.decode(value).map_err(|_| invalid())?;
                    opc.try_add_part(Box::new(BlobPart::new(part(key)?, ct.to_owned(), data)))?;
                },
                "image" | "ole" | "package" | "link" => {},
                _ => {
                    let &(_, expected, ct, rt) =
                        PARTS.iter().find(|p| p.0 == kind).ok_or_else(invalid)?;
                    if root(value)? != expected {
                        return Err(invalid());
                    }
                    let target = if kind == expected {
                        format!("{kind}.xml")
                    } else {
                        format!("{kind}{}.xml", names.len() + 1)
                    };
                    let name = part(&target)?;
                    opc.try_add_owned_xml_part_bytes(
                        name.clone(),
                        ct.to_owned(),
                        Arc::new(value.as_bytes().to_vec()),
                    )?;
                    relate(opc, &document, rt, &target, id)?;
                    names.push((id, name));
                },
            }
        }
        for (key, value) in props.iter() {
            let Some((kind, edge)) = key.as_str().split_once('/') else {
                continue;
            };
            let (relationship, prefix) = match kind {
                "link" => (rt::HYPERLINK, ""),
                "image" => (rt::IMAGE, "media/"),
                "ole" => (rt::OLE_OBJECT, "embeddings/"),
                "package" => (rt::PACKAGE, "embeddings/"),
                _ => continue,
            };
            let (owner, id) = edge.split_once('/').ok_or_else(invalid)?;
            let owner = if owner == "body" {
                &document
            } else {
                &names
                    .iter()
                    .find(|(id, _)| *id == owner)
                    .ok_or_else(invalid)?
                    .1
            };
            let target = value.as_text().ok_or_else(invalid)?;
            if relationship == rt::HYPERLINK && !target.is_empty() {
                opc.get_part_mut(owner)?.rels_mut().try_add_relationship(
                    relationship.to_owned(),
                    target.to_owned(),
                    id.to_owned(),
                    TargetMode::External,
                )?;
                continue;
            }
            if !target.starts_with(prefix) || !seen.contains(target) {
                return Err(invalid());
            }
            relate(opc, owner, relationship, target, id)?;
        }
        let after = Arc::new(insert(&before, &blocks, section)?);
        if after == before {
            return Err(invalid());
        }
        opc.get_part_mut(&document)?
            .set_blob_shared(Arc::clone(&after));
        let changed = edit.commit()?.into_package();
        Ok(Commit::from_main(
            self.adopt_eager_package(changed),
            before,
            after,
            1,
        ))
    }
}

/// Merge the ordered, one-based positions into the body in a single pass.
/// The input comes from the paragraph and table writers on a new document.
fn insert(
    before: &[u8],
    blocks: &[Option<(&str, &str)>],
    section: Option<&str>,
) -> Result<Vec<u8>> {
    let mut reader = quick_xml::Reader::from_reader(before);
    let mut out = Vec::with_capacity(before.len());
    let mut copied = 0;
    let mut at = 0;
    let mut depth = 0;
    let mut replaced = false;
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| invalid())?;
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                if depth == 2 {
                    while let Some(Some((_, xml))) = blocks.get(at) {
                        out.extend_from_slice(&before[copied..start]);
                        copied = start;
                        out.extend_from_slice(xml.as_bytes());
                        at += 1;
                    }
                    at += 1;
                    if tag.name().as_ref() == b"w:sectPr"
                        && let Some(xml) = section
                    {
                        if replaced {
                            return Err(invalid());
                        }
                        replaced = true;
                        if matches!(event, Event::Start(_)) {
                            reader.read_to_end(tag.name()).map_err(|_| invalid())?;
                        }
                        out.extend_from_slice(&before[copied..start]);
                        copied = reader.buffer_position() as usize;
                        out.extend_from_slice(xml.as_bytes());
                        continue;
                    }
                }
                depth += usize::from(matches!(event, Event::Start(_)));
            },
            Event::End(_) => depth -= 1,
            Event::Eof => break,
            _ => {},
        }
    }
    if let Some((key, _)) = blocks
        .get(at.saturating_sub(1)..)
        .into_iter()
        .flatten()
        .flatten()
        .next()
    {
        return Err(invalid().with_property_wire(*key));
    }
    if section.is_some() != replaced {
        return Err(invalid());
    }
    out.extend_from_slice(&before[copied..]);
    Ok(out)
}

impl Docx {
    pub(crate) fn blank_body(&self) -> Result<bool> {
        let template = litchi_docx::Package::new()?;
        let blank = template.document()?.body_blocks()?;
        let blocks = super::nav::load_body(self)?;
        Ok(blocks.len() == blank.len()
            && blocks
                .iter()
                .zip(blank.iter())
                .all(|(a, b)| a.xml_bytes() == b.xml_bytes()))
    }
}

// A catalogue collision changes every use of a list, including nested
// tables in a note or header. Preserve the rest of the XML verbatim.
fn renumber(xml: &str, lists: &std::collections::HashMap<i64, i64>) -> Result<Option<String>> {
    use quick_xml::name::ResolveResult;
    use std::fmt::Write as _;
    let word = |ns: ResolveResult<'_>| matches!(ns, ResolveResult::Bound(uri) if uri.as_ref()==WORD.as_bytes());
    let mut reader = quick_xml::reader::NsReader::from_str(xml);
    let mut rewritten = String::new();
    let mut copied = 0;
    loop {
        match reader.read_event().map_err(|_| invalid())? {
            Event::Start(tag) | Event::Empty(tag)
                if tag.local_name().as_ref() == b"numId"
                    && word(reader.resolver().resolve_element(tag.name()).0) =>
            {
                for attr in tag.attributes() {
                    let a = attr.map_err(|_| invalid())?;
                    let (ns, local) = reader.resolver().resolve_attribute(a.key);
                    if local.as_ref() != b"val" || !word(ns) {
                        continue;
                    }
                    let id = std::str::from_utf8(&a.value)
                        .ok()
                        .and_then(|s| s.parse::<i64>().ok())
                        .ok_or_else(invalid)?;
                    if let Some(new) = lists.get(&id) {
                        let start = (a.value.as_ptr() as usize)
                            .checked_sub(xml.as_ptr() as usize)
                            .ok_or_else(invalid)?;
                        rewritten.push_str(xml.get(copied..start).ok_or_else(invalid)?);
                        write!(rewritten, "{new}").unwrap();
                        copied = start + a.value.len();
                    }
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok((copied > 0).then(|| {
        rewritten.push_str(&xml[copied..]);
        rewritten
    }))
}
