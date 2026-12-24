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
            let owner = Owner::Story {
                target: StoryTarget::Part(name),
                part: name.to_owned(),
            };
            let mut pictures = BTreeSet::new();
            let setting = matches!(operation, WatermarkEdit::Set(..));
            let tree;
            let (bare, mark) = if setting {
                tree = placement::header(&xml)?;
                let mut marks = shape::find(&tree);
                let Some(mark) = marks.next() else {
                    continue;
                };
                if marks.next().is_some() {
                    return Err(Error::Watermark(""));
                }
                mark.pictures(&mut pictures);
                (Vec::new(), Some(mark))
            } else {
                let bare = placement::strip(&xml, strict, &mut pictures)?;
                if !adding && bare == *xml {
                    continue;
                }
                (bare, None)
            };
            if let (Some(mark), Some(p)) = (&mark, change) {
                mark.accepts(p, image.is_some())?;
            }
            let related = self.owner_relationships(&owner)?;
            let id = match image {
                Some(image) if !setting || !self.shows(&related, &pictures, image)? => {
                    Some(self.watermark_image(&owner, name, image, &mut shared)?)
                },
                _ => None,
            };
            let after = if let Some(p) = change {
                match &mark {
                    Some(mark) => mark.rewrite(&xml, p, id.as_deref(), resolve)?,
                    None => {
                        placement::insert(&bare, index + 1, strict, p, image.zip(id.as_deref()))?
                    },
                }
            } else if bare == placement::empty_header(strict).as_bytes()
                && related.iter().all(|r| pictures.contains(&r.0))
            {
                seen = true;
                dropped.insert(entry.relationship_id().to_owned());
                continue;
            } else {
                bare
            };
            seen = true;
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
        related: &[(String, String, Option<String>)],
        ids: &BTreeSet<String>,
        image: &ImageWatermark,
    ) -> Result<bool> {
        let mut same = 0;
        for (id, _, target) in related {
            if ids.contains(id)
                && let Some(target) = target
                && let Some(stored) = self.part_payload(target)?
                && stored.as_slice() == image.data()
            {
                same += 1;
            }
        }
        Ok(same == ids.len())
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
            return self.stage_relationship_of(owner, &kind, target, Arc::new([]));
        }
        let format = image.format();
        let extension = format!(".{}", format.extension());
        let (media, id) = self.stage_part_of(
            owner,
            &kind,
            ("media/", "image", &extension),
            false,
            format.mime_type(),
            image.data().to_vec(),
        )?;
        *shared = Some(PackURI::new(media).map_err(crate::Error::Uri)?);
        Ok(id)
    }
}
