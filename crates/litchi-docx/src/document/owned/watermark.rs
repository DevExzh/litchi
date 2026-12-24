//! Stage the header references, VML shapes and shared media as one document edit.
mod shape;

use super::{Edit, StoryTarget, stories};
use crate::ImageWatermark;
use crate::Package;
use crate::document::transaction::{GraphChange, PartRelationship};
use crate::document::{ElementPath, ElementStep, Error, Refusal, Result, TransferRelationship};
use crate::header_footer::{Kind, Role};
use crate::section::{Inventory, Ownership};
use litchi_core::Position;
use litchi_opc::PackURI;
use shape::invalid;
use std::sync::Arc;

pub use shape::WatermarkShape;

/// A document watermark operation. The image is stored once across header kinds.
#[derive(Debug, Clone, Copy)]
pub enum WatermarkEdit<'a> {
    /// Insert a new watermark in each header.
    Add(&'a WatermarkShape, Option<&'a ImageWatermark>),
    /// Update only the supplied properties.
    Set(&'a WatermarkShape, Option<&'a ImageWatermark>),
    /// Remove the watermark and release unused image relationships.
    Remove,
}

impl Edit<Package> {
    /// Apply a watermark operation to the document's headers.
    ///
    /// # Errors
    /// Returns an error for a missing or ambiguous shape, incompatible properties,
    /// an unreadable header or a section whose raw XML cannot be located.
    pub fn edit_watermark(&mut self, operation: WatermarkEdit<'_>) -> Result<()> {
        let (change, image) = match operation {
            WatermarkEdit::Add(p, image) | WatermarkEdit::Set(p, image) => (Some(p), image),
            WatermarkEdit::Remove => (None, None),
        };
        let strict = self.is_strict()?;
        let adding = matches!(operation, WatermarkEdit::Add(..));
        if adding {
            if change.and_then(|p| p.text.as_ref()).is_some() == image.is_some() {
                return Err(invalid());
            }
            self.watermark_headers(strict)?;
        }
        let mut shared = None;
        let mut seen = false;
        for (index, entry) in self
            .header_footer_entries()?
            .iter()
            .filter(|e| e.role() == Role::Header)
            .enumerate()
        {
            let name = entry.name();
            let xml = self.part_payload(name)?.ok_or_else(invalid)?;
            let tree = shape::scan(&xml)?;
            if !tree.root()?.is(b"hdr") {
                return Err(invalid());
            }
            let mut marks = shape::find(&tree);
            let mark = marks.next();
            if marks.next().is_some() || (adding && mark.is_some()) {
                return Err(Error::Refused {
                    position: 0,
                    reason: Refusal::StoryReference,
                });
            }
            if !adding && mark.is_none() {
                continue;
            }
            seen = true;
            let previous = mark.as_ref().and_then(|m| m.values.image_id.as_ref());
            if !adding
                && (image.is_some() && previous.is_none()
                    || previous.is_some()
                        && change.is_some_and(|p| {
                            p.text.is_some()
                                || p.font.is_some()
                                || p.size.is_some()
                                || p.color.is_some()
                                || p.opacity.is_some()
                        }))
            {
                return Err(invalid());
            }
            let owner = self.owner(Some(StoryTarget::Part(name)))?;
            let id = if let Some(picture) = image {
                let current = match previous {
                    Some(id) => self.owner_target(&owner, id)?,
                    None => None,
                };
                if let Some(target) = current
                    && self
                        .part_payload(&target)?
                        .is_some_and(|b| b.as_slice() == picture.data())
                {
                    previous.cloned()
                } else {
                    Some(self.watermark_image(name, picture, strict, &mut shared)?)
                }
            } else {
                None
            };
            let after = if let Some(existing) = &mark {
                existing.rewrite(&xml, change, id.as_deref())?
            } else {
                shape::insert(
                    &xml,
                    &tree,
                    u32::try_from(index + 1).map_err(|_| invalid())?,
                    strict,
                    change.ok_or_else(invalid)?,
                    image.zip(id.as_deref()),
                )?
            };
            if after != *xml {
                self.replace_part(name, after)?;
                if let Some(old) = previous
                    && (change.is_none() || id.is_some())
                {
                    self.drop_released(&owner, &[old.clone()].into())?;
                }
            }
        }
        if !seen {
            return Err(invalid());
        }
        Ok(())
    }

    fn watermark_image(
        &mut self,
        name: &str,
        image: &ImageWatermark,
        strict: bool,
        shared: &mut Option<PackURI>,
    ) -> Result<String> {
        let owner = self.owner(Some(StoryTarget::Part(name)))?;
        let kind = format!("{}/image", stories::relationships_namespace(strict));
        let Some(media) = shared else {
            let format = image.format();
            let id = self.add_owner_part(
                &owner,
                (
                    &kind,
                    "media/",
                    "image",
                    &format!(".{}", format.extension()),
                ),
                format.mime_type(),
                image.data().to_vec(),
            )?;
            *shared = Some(
                PackURI::new(self.owner_target(&owner, &id)?.ok_or_else(invalid)?)
                    .map_err(crate::Error::Uri)?,
            );
            return Ok(id);
        };
        let rels = self.owner_relationships(&owner)?;
        let mut n = rels.len() + 1;
        let id = loop {
            let id = format!("rId{n}");
            if !rels.iter().any(|r| r.0 == id) {
                break id;
            }
            n += 1;
        };
        let uri = PackURI::new(name.to_owned()).map_err(crate::Error::Uri)?;
        self.inner_mut()?.stage_graph_change(
            Arc::new(GraphChange {
                parts: Arc::new([]),
                relationships: Arc::new([]),
                replaced: Arc::new([]),
                part_relationships: Arc::new([PartRelationship {
                    part: name.to_owned(),
                    relationship: TransferRelationship {
                        id: id.clone(),
                        relationship_type: kind,
                        target: media.relative_ref(uri.base_uri()),
                        external: false,
                    },
                }]),
            }),
            true,
        )?;
        Ok(id)
    }

    // Only the first section lacks a predecessor. Add missing kinds there,
    // leaving later inheritance and the title/even-page switches untouched.
    fn watermark_headers(&mut self, strict: bool) -> Result<()> {
        let snapshot = self.projected()?;
        let xml = snapshot.xml_bytes();
        let limits = self.package.semantic_limits().sections_value();
        let inventory = Inventory::parse(xml, limits)?.bind_source_spans(xml, limits);
        let first = inventory.sections().first().ok_or_else(invalid)?;
        let w = snapshot.word_namespace();
        let r = stories::relationships_namespace(strict);
        let mut refs = String::new();
        for kind in [Kind::Primary, Kind::FirstPage, Kind::EvenPage] {
            if first
                .headers()
                .iter()
                .any(|reference| reference.kind == kind)
            {
                continue;
            }
            let (_, id) = self.stage_related_part(
                &format!("{r}/header"),
                ("", "header", ".xml"),
                false,
                litchi_opc::constants::content_type::WML_HEADER,
                format!(r#"<w:hdr xmlns:w="{w}"/>"#).into_bytes(),
            )?;
            use std::fmt::Write as _;
            write!(
                refs,
                r#"<w:headerReference xmlns:w="{w}" xmlns:r="{r}" w:type="{}" r:id="{id}"/>"#,
                kind.to_xml()
            )
            .map_err(|_| invalid())?;
        }
        if refs.is_empty() {
            return Ok(());
        }
        let edit = self.inner_mut()?;
        if first.ownership() == Ownership::Implicit {
            let section = format!(r#"<w:sectPr xmlns:w="{w}">{refs}</w:sectPr>"#);
            edit.append_body_section(&Arc::new(section.into_bytes()))?;
        } else {
            let (start, end) = inventory
                .source_span(first.position())
                .ok_or_else(invalid)?
                .range();
            let section = &xml[start..end];
            let tree = crate::part_scan::scan(section, 1)?;
            let after = stories::insert_reference(section, &tree, refs.as_bytes())?;
            if matches!(first.ownership(), Ownership::Paragraph(_)) {
                let pos = (0..snapshot.paragraph_count())
                    .map(Position::new)
                    .find(|&pos| {
                        snapshot.paragraph_span(pos).is_some_and(|(p, len)| {
                            p as usize <= start && end <= p as usize + len as usize
                        })
                    })
                    .ok_or_else(invalid)?;
                let path = ElementPath::new([ElementStep::Paragraph(pos)]);
                let before = Arc::new(edit.element_xml(&path)?.to_vec());
                let offset = snapshot.paragraph_span(pos).ok_or_else(invalid)?.0 as usize;
                let new = crate::part_scan::splice(&before, start - offset, end - offset, &after);
                edit.replace_element(&path, &before, &Arc::new(new))?;
            } else {
                edit.replace_body_section(&Arc::new(section.to_vec()), &Arc::new(after))?;
            }
        }
        Ok(())
    }
}
