//! Stage the header references, VML shapes and shared media as one document edit.
mod alternate;
mod headers;
mod placement;
mod shape;

use super::{Edit, StoryTarget, stories};
use crate::ImageWatermark;
use crate::Package;
use crate::document::transaction::{GraphChange, PartRelationship};
use crate::document::{Error, Result, TransferRelationship};
use crate::header_footer::Role;
use litchi_opc::PackURI;
use shape::invalid;
use std::collections::BTreeSet;
use std::sync::Arc;

pub(in crate::document) use headers::implicit_section;
pub use shape::WatermarkShape;
pub(super) use shape::may_hold;

/// A document watermark operation. The image is stored once across header kinds.
#[derive(Debug, Clone, Copy)]
pub enum WatermarkEdit<'a> {
    /// Insert or replace a watermark in each header.
    Add(&'a WatermarkShape, Option<&'a ImageWatermark>),
    /// Update only the supplied properties.
    Set(&'a WatermarkShape, Option<&'a ImageWatermark>),
    /// Remove the watermark and release unused image relationships.
    Remove,
}

impl Edit<Package> {
    /// Apply a watermark operation to the document's headers. `resolve` normalizes
    /// a VML colour, including any palette suffix, for equality checks.
    ///
    /// # Errors
    /// Returns an error for a missing or ambiguous shape, incompatible properties,
    /// an unreadable header or a section whose raw XML cannot be located.
    pub fn edit_watermark(
        &mut self,
        operation: WatermarkEdit<'_>,
        resolve: fn(&str) -> Option<String>,
    ) -> Result<()> {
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
            self.add_watermark_headers(strict)?;
        }
        let mut shared = None;
        let mut dropped = BTreeSet::new();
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
            let marks: Vec<_> = shape::find(&tree).collect();
            if !adding && marks.is_empty() {
                continue;
            }
            seen = true;
            let owner = self.owner(Some(StoryTarget::Part(name)))?;
            // Both forms of a picture watermark name it by a relationship.
            let pictures: BTreeSet<String> = marks
                .iter()
                .flat_map(|m| [m.values.image_id.as_deref(), m.alternate_image()])
                .flatten()
                .map(str::to_owned)
                .collect();
            let after = match operation {
                WatermarkEdit::Remove => placement::strip(&xml, &tree)?,
                WatermarkEdit::Add(p, _) => {
                    let number = u32::try_from(index + 1).map_err(|_| invalid())?;
                    let id = image
                        .map(|picture| self.watermark_image(name, picture, strict, &mut shared))
                        .transpose()?;
                    let picture = image.zip(id.as_deref());
                    if marks.is_empty() {
                        placement::insert(&xml, &tree, number, strict, p, picture)
                    } else {
                        let bare = placement::strip(&xml, &tree)?;
                        placement::insert(&bare, &shape::scan(&bare)?, number, strict, p, picture)
                    }
                },
                WatermarkEdit::Set(p, _) => {
                    let [mark] = marks.as_slice() else {
                        return Err(Error::Watermark(""));
                    };
                    mark.accepts(p, image.is_some())?;
                    let mut same = true;
                    if let Some(picture) = image {
                        for id in &pictures {
                            let target = self.owner_target(&owner, id)?;
                            let stored = target.map(|t| self.part_payload(&t)).transpose()?;
                            same &= stored
                                .flatten()
                                .is_some_and(|b| b.as_slice() == picture.data());
                        }
                    }
                    let id = match image {
                        Some(picture) if !same => {
                            Some(self.watermark_image(name, picture, strict, &mut shared)?)
                        },
                        _ => None,
                    };
                    mark.rewrite(&xml, p, id.as_deref(), resolve)?
                },
            };
            if after == *xml {
                continue;
            }
            if matches!(operation, WatermarkEdit::Remove)
                && after == placement::empty_header(self.projected()?.word_namespace()).as_bytes()
                && self
                    .owner_relationships(&owner)?
                    .iter()
                    .all(|r| pictures.contains(&r.0))
            {
                dropped.insert(entry.relationship_id().to_owned());
                continue;
            }
            self.replace_part(name, after)?;
            if !pictures.is_empty() {
                self.drop_released(&owner, &pictures)?;
            }
        }
        if !dropped.is_empty() {
            self.drop_watermark_headers(&dropped)?;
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
}
