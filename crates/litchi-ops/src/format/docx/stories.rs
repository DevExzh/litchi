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

mod admission;
mod canvas;
mod capture;
pub(crate) use capture::{Losses, Selection, Stories};

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
pub(crate) const LIMIT: usize = 4 * 1024 * 1024;
// Each OPC addition checks its name against existing names. Bound that
// work independently of the number of anchors or references to a picture.
const MAX_PARTS: usize = 128;
const LABEL: &str = r#" string="{wordStories.text}""#;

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

fn block_root(tag: &str) -> bool {
    matches!(
        tag,
        "p" | "tbl"
            | "sdt"
            | "bookmarkStart"
            | "bookmarkEnd"
            | "commentRangeStart"
            | "commentRangeEnd"
            | "moveFromRangeStart"
            | "moveFromRangeEnd"
            | "moveToRangeStart"
            | "moveToRangeEnd"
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
        let admitted = admission::check(
            props,
            Some(opc),
            &document,
            admission::Source::Replay(lists),
        )?;
        let after = Arc::new(insert(
            &before,
            &admitted.blocks,
            admitted.section.as_deref(),
        )?);
        if after == before {
            return Err(admission::error("section", "empty story edit"));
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
    blocks: &[Option<(&str, std::borrow::Cow<'_, str>)>],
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
        return Err(admission::error(
            key,
            "block position is beyond the document body",
        ));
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
