//! Word stories and the blocks that anchor them form one graph. Import
//! them together, after the ordinary paragraph, table and list commands.
//! Only the template's final section and untouched style and theme parts
//! may be replaced. Every other block, part and relationship is an insertion.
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
mod styles;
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
        prefix: Option<usize>,
    ) -> Result<(Commit, Vec<Error>)> {
        self.edit_policy()?;
        let package = match self.owner() {
            DocxOwner::Eager(p) => p.clone(),
            DocxOwner::Source(p) => self.promoted(p)?,
        };
        package.check_document_edit_policy()?;
        if prefix.is_none() && !package.story_parts()?.is_empty() {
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
        let admitted =
            admission::check(props, Some(opc), &document, Some(lists), prefix.is_some())?;
        let after = Arc::new(insert(
            &before,
            &admitted.blocks,
            admitted.section.as_deref().filter(|_| prefix.is_none()),
            prefix.unwrap_or(0),
        )?);
        if after == before && prefix.is_none() {
            return Err(admission::error("section", "empty story edit"));
        }
        opc.get_part_mut(&document)?
            .set_blob_shared(Arc::clone(&after));
        let changed = edit.commit()?.into_package();
        Ok((
            Commit::from_main(self.adopt_eager_package(changed), before, after, 1)
                .with_related_bytes(admitted.merged),
            admitted.warnings,
        ))
    }
}

/// Merge the ordered, one-based positions into the body in a single pass.
/// Positions exclude the original body. Skip that prefix before inserting
/// any block or inspecting the last section.
fn insert(
    before: &[u8],
    blocks: &[Option<(&str, std::borrow::Cow<'_, str>)>],
    section: Option<&str>,
    mut prefix: usize,
) -> Result<Vec<u8>> {
    let origin = litchi_core::xml::ReaderOrigin::of(before).skipped();
    let mut reader = quick_xml::Reader::from_reader(before);
    let mut out = Vec::with_capacity(before.len());
    let mut copied = 0;
    let mut at = 0;
    let mut depth = 0;
    let mut replaced = false;
    let mut final_section = false;
    loop {
        let start = origin + reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| invalid())?;
        let block = depth == 2 && matches!(event, Event::Start(_) | Event::Empty(_));
        let tail = depth == 2 && !final_section && matches!(event, Event::End(_));
        if (block || tail) && prefix == 0 {
            while let Some(Some((_, xml))) = blocks.get(at) {
                out.extend_from_slice(&before[copied..start]);
                copied = start;
                out.extend_from_slice(xml.as_bytes());
                at += 1;
            }
            at += 1;
        }
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                if block && prefix != 0 {
                    prefix -= 1;
                } else if block && tag.local_name().as_ref() == b"sectPr" {
                    final_section = true;
                    if let Some(xml) = section {
                        if replaced {
                            return Err(invalid());
                        }
                        replaced = true;
                        if matches!(event, Event::Start(_)) {
                            reader.read_to_end(tag.name()).map_err(|_| invalid())?;
                        }
                        out.extend_from_slice(&before[copied..start]);
                        copied = origin + reader.buffer_position() as usize;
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
    pub(crate) fn dump_offsets(&self) -> Result<(usize, usize)> {
        let body = super::nav::load_body(self)?;
        Ok((
            body.count(litchi_docx::BlockKind::Paragraph),
            body.count(litchi_docx::BlockKind::Table),
        ))
    }

    pub(crate) fn story_prefix(&self) -> Result<Option<usize>> {
        let template = litchi_docx::Package::new()?;
        let blank = template.document()?.body_blocks()?;
        let blocks = super::nav::load_body(self)?;
        let fresh = blocks.len() == blank.len()
            && blocks
                .iter()
                .zip(blank.iter())
                .all(|(a, b)| a.xml_bytes() == b.xml_bytes());
        Ok(
            (!fresh)
                .then(|| blocks.len() - blocks.count(litchi_docx::BlockKind::SectionProperties)),
        )
    }
}
