//! Stage the header references, VML shapes and shared media as one document edit.
mod alternate;
mod headers;
mod placement;
mod shape;

use super::equation_object::Owner;
use super::{Edit, StoryTarget, stories};
use crate::ImageWatermark;
use crate::Package;
use crate::document::{Error, Result};
use crate::header_footer::Role;
use litchi_opc::PackURI;
use shape::invalid;
use std::collections::BTreeSet;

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
            let marked = shape::find(&tree).next().is_some();
            if !adding && !marked {
                continue;
            }
            seen = true;
            let owner = self.owner(Some(StoryTarget::Part(name)))?;
            let mut pictures = BTreeSet::new();
            let after = if let WatermarkEdit::Set(p, _) = operation {
                let mut marks = shape::find(&tree);
                let (Some(mark), None) = (marks.next(), marks.next()) else {
                    return Err(Error::Watermark(""));
                };
                mark.accepts(p, image.is_some())?;
                mark.pictures(&mut pictures);
                let id = match image {
                    Some(picture) if !self.shows(&owner, &pictures, picture)? => {
                        Some(self.watermark_image(&owner, name, picture, &mut shared)?)
                    },
                    _ => None,
                };
                mark.rewrite(&xml, p, id.as_deref(), resolve)?
            } else {
                let bare = placement::strip(&xml, &mut pictures)?;
                if let Some(p) = change {
                    let number = u32::try_from(index + 1).map_err(|_| invalid())?;
                    let id = match image {
                        Some(picture) => {
                            Some(self.watermark_image(&owner, name, picture, &mut shared)?)
                        },
                        None => None,
                    };
                    placement::insert(&bare, number, strict, p, image.zip(id.as_deref()))?
                } else if bare == placement::empty_header(strict).as_bytes()
                    && self
                        .owner_relationships(&owner)?
                        .iter()
                        .all(|r| pictures.contains(&r.0))
                {
                    dropped.insert(entry.relationship_id().to_owned());
                    continue;
                } else {
                    bare
                }
            };
            if after == *xml {
                continue;
            }
            self.replace_part(name, after)?;
            if !pictures.is_empty() {
                self.drop_released(&owner, &pictures)?;
            }
        }
        if !dropped.is_empty() {
            self.drop_watermark_headers(&dropped, strict)?;
        }
        if !seen {
            return Err(invalid());
        }
        Ok(())
    }

    /// Whether every picture relationship in `ids` leads to `image`.
    fn shows(
        &self,
        owner: &Owner<'_>,
        ids: &BTreeSet<String>,
        image: &ImageWatermark,
    ) -> Result<bool> {
        for id in ids {
            let same = match self.owner_target(owner, id)? {
                Some(target) => self
                    .part_payload(&target)?
                    .is_some_and(|stored| stored.as_slice() == image.data()),
                None => false,
            };
            if !same {
                return Ok(false);
            }
        }
        Ok(true)
    }

    fn watermark_image(
        &mut self,
        owner: &Owner<'_>,
        name: &str,
        image: &ImageWatermark,
        shared: &mut Option<PackURI>,
    ) -> Result<String> {
        let kind = format!(
            "{}/image",
            stories::relationships_namespace(self.is_strict()?)
        );
        if let Some(media) = shared {
            let uri = PackURI::new(name.to_owned()).map_err(crate::Error::Uri)?;
            let target = media.relative_ref(uri.base_uri());
            return self.relate_from_part(owner, name.to_owned(), &kind, target, None);
        }
        let format = image.format();
        let id = self.add_owner_part(
            owner,
            (
                &kind,
                "media/",
                "image",
                &format!(".{}", format.extension()),
            ),
            format.mime_type(),
            image.data().to_vec(),
        )?;
        let target = self.owner_target(owner, &id)?.ok_or_else(invalid)?;
        *shared = Some(PackURI::new(target).map_err(crate::Error::Uri)?);
        Ok(id)
    }
}
