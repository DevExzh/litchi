//! Images that shape and cell fills embed in a slide.

use std::collections::HashMap;

use litchi_opc::constants::relationship_type::{IMAGE, STRICT_IMAGE};
use litchi_opc::{BlobPart, OpcPackage, PackURI, Part};

use super::super::TextAssignment;
use super::{
    Edit, available_transfer_name, conformance_image_relationship, invalid,
    remove_unreferenced_dependencies, shape_relationship_ids, transfer_reservations,
};
use crate::media_parts::Conformance;
use crate::{Error, ImageFormat, Result};

/// The part that holds `data` in `package`: an equal image under
/// `/ppt/media/`, or a new part. Of several equal images the first by name is
/// taken, so that equal edits write equal files.
pub(super) fn embed_image(
    package: &mut OpcPackage,
    data: &[u8],
    format: Option<&ImageFormat>,
) -> Result<PackURI> {
    let (mime, extension) = match format {
        Some(format) => (format.mime_type(), format.extension()),
        None => litchi_ooxml_common::picture::svg_type(data)
            .ok_or_else(|| invalid("the image must be a well-formed SVG without a DTD"))?,
    };
    let mut equal: Option<&PackURI> = None;
    for part in package.iter_parts() {
        if equal.is_none_or(|name| part.partname().as_str() < name.as_str())
            && part.content_type() == mime
            && part.partname().as_str().starts_with("/ppt/media/")
            && part.payload_len()? == data.len()
            && package.get_part(part.partname())?.blob() == data
        {
            equal = Some(part.partname());
        }
    }
    if let Some(name) = equal {
        return Ok(name.clone());
    }
    let preferred = PackURI::new(format!("/ppt/media/image1.{extension}"))?;
    let name = available_transfer_name(&preferred, &transfer_reservations(package))?;
    package.try_add_part(Box::new(BlobPart::new(
        name.clone(),
        mime.to_owned(),
        data.to_vec(),
    )))?;
    Ok(name)
}

/// Drop the image relationships of `owner` that `before` names and `next`,
/// its new content, no longer uses. Returns the parts they named.
pub(super) fn retire_images(
    owner: &mut dyn Part,
    before: &[u8],
    next: &[u8],
    added: &mut dyn Iterator<Item = String>,
) -> Result<Vec<PackURI>> {
    let mut used = shape_relationship_ids(before, owner.rels())?;
    used.extend(added);
    let after = shape_relationship_ids(next, owner.rels())?;
    let mut removed = Vec::new();
    for id in used.difference(&after) {
        if owner
            .rels()
            .get(id)
            .is_some_and(|r| matches!(r.reltype(), IMAGE | STRICT_IMAGE))
            && let Some(relationship) = owner.rels_mut().remove(id)
            && !relationship.is_external()
        {
            removed.push(relationship.target_partname()?);
        }
    }
    Ok(removed)
}

/// Rewrites the slide XML for some chunks of assignments. Returns the new XML,
/// if it changed, and the number of changes.
type Stage<'s> =
    &'s mut dyn FnMut(&[u8], &[&[TextAssignment<'_>]]) -> Result<(Option<Vec<u8>>, usize)>;

impl Edit {
    /// Whether `chunks` add or remove an image of the slide `xml`.
    pub(super) fn edits_picture_fills(xml: &[u8], chunks: &[&[TextAssignment<'_>]]) -> bool {
        let mut edits = chunks.iter().copied().flatten();
        edits.clone().any(TextAssignment::has_picture)
            || (edits.any(TextAssignment::paints)
                && memchr::memmem::find(xml, b"blipFill").is_some())
    }

    /// Stage text and drawing properties with the images they embed. Images
    /// the slide no longer uses leave the package. `stage` rewrites the slide
    /// XML for the resolved assignments.
    pub(super) fn stage_picture_fills(
        &mut self,
        part: &PackURI,
        chunks: &[&[TextAssignment<'_>]],
        stage: Stage<'_>,
    ) -> Result<usize> {
        let maximum = self.source_ref()?.limits.max_patch_bytes();
        let mut candidate = self.working.clone();
        let conformance = if super::super::insert::strict(candidate.get_part(part)?.blob())? {
            Conformance::Strict
        } else {
            Conformance::Transitional
        };
        let mut added = HashMap::new();
        let mut preview = None;
        for edit in chunks.iter().copied().flatten() {
            let Some(data) = edit.picture_image() else {
                continue;
            };
            if added.contains_key(data) {
                continue;
            }
            if data.len() > maximum {
                return Err(Error::Limit {
                    kind: crate::opened::LimitKind::PatchBytes,
                    observed: data.len(),
                    maximum,
                });
            }
            let format = ImageFormat::detect_from_bytes(data);
            let name = embed_image(&mut candidate, data, format.as_ref())?;
            if format.is_none() && preview.is_none() {
                preview = super::picture::preview(&mut candidate, part, conformance, true)?;
            }
            let id = candidate.get_part_mut(part)?.relate_to(
                &name.relative_ref(part.base_uri()),
                conformance_image_relationship(conformance),
            );
            added.insert(data, (id, format.is_none()));
        }
        let pictures: Vec<_> = chunks
            .iter()
            .copied()
            .flatten()
            .map(|edit| {
                let source = edit.picture_image().and_then(|data| added.get(data));
                edit.resolved_picture(
                    source.map(|(id, _)| id.as_str()),
                    source.filter(|(_, svg)| *svg).and(preview.as_deref()),
                )
            })
            .collect();
        let mut pictures = pictures.iter().map(Option::as_ref);
        let resolved: Vec<Vec<TextAssignment<'_>>> = chunks
            .iter()
            .map(|chunk| {
                let edits = chunk.iter().zip(&mut pictures);
                edits
                    .map(|(edit, picture)| edit.with_resolved_picture(picture))
                    .collect()
            })
            .collect();
        let resolved: Vec<&[TextAssignment<'_>]> = resolved.iter().map(Vec::as_slice).collect();
        let owner = candidate.get_part_mut(part)?;
        let before = owner.blob_arc();
        let (next, changed) = stage(&before, &resolved)?;
        if let Some(next) = next {
            let removed = retire_images(
                owner,
                &before,
                &next,
                &mut added.into_values().map(|(id, _)| id).chain(preview),
            )?;
            owner.set_blob(next);
            remove_unreferenced_dependencies(&mut candidate, removed)?;
            self.working = candidate;
            self.note_scene_read(part);
        }
        Ok(changed)
    }
}
