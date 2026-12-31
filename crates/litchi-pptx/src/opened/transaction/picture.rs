//! Picture image replacement and shape descriptions.
//!
//! [`Edit::set_picture_image`] points a picture's `a:blip@r:embed` at a new
//! image part and drops the old relationship and part when nothing else
//! uses them; [`Edit::set_shape_description`] sets or removes the
//! `p:cNvPr@descr` alternative text of any shape-tree element. Both are
//! lexical: only the changed attribute value and the relationship and part
//! entries change.

use std::ops::Range;

use litchi_drawingml::lexical::escape_attribute;
use litchi_opc::{BlobPart, PackURI};

use super::{
    Edit, available_transfer_name, conformance_image_relationship, invalid,
    remove_unreferenced_dependencies, transfer_reservations,
};
use crate::{Error, Result};

/// The largest description written, in bytes.
pub(super) const MAX_DESCRIPTION_BYTES: usize = 64 * 1024;

/// The first attribute whose local name is `local` (any prefix) of a raw
/// start tag: its value span, its qualified name and its whole span.
#[cfg(feature = "equation")]
pub(super) fn attribute_value(
    tag: &[u8],
    local: &[u8],
) -> Option<(Range<usize>, Vec<u8>, Range<usize>)> {
    attribute_matching(tag, |key| key.rsplit(|b| *b == b':').next() == Some(local))
        .map(|(value, key, whole)| (value, tag[key].to_vec(), whole))
}

pub(super) fn unqualified_attribute(
    tag: &[u8],
    name: &[u8],
) -> Option<(Range<usize>, Vec<u8>, Range<usize>)> {
    attribute_matching(tag, |key| key == name)
        .map(|(value, key, whole)| (value, tag[key].to_vec(), whole))
}

/// The value of the attribute `name`, without a copy of its name.
pub(super) fn unqualified_value(tag: &[u8], name: &[u8]) -> Option<Range<usize>> {
    attribute_matching(tag, |key| key == name).map(|(value, _, _)| value)
}

/// The ranges of the value, the name and the whole of the first attribute
/// whose name matches.
fn attribute_matching(
    tag: &[u8],
    matches: impl Fn(&[u8]) -> bool,
) -> Option<(Range<usize>, Range<usize>, Range<usize>)> {
    let mut at = 1;
    while at < tag.len() && !tag[at].is_ascii_whitespace() && tag[at] != b'>' && tag[at] != b'/' {
        at += 1;
    }
    loop {
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        let start = at;
        while at < tag.len() && tag[at] != b'=' && !tag[at].is_ascii_whitespace() {
            if tag[at] == b'>' || tag[at] == b'/' {
                return None;
            }
            at += 1;
        }
        let key = start..at;
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        if tag.get(at) != Some(&b'=') {
            return None;
        }
        at += 1;
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        let quote = *tag.get(at)?;
        if quote != b'"' && quote != b'\'' {
            return None;
        }
        at += 1;
        let value = at;
        while at < tag.len() && tag[at] != quote {
            at += 1;
        }
        if at >= tag.len() {
            return None;
        }
        if matches(&tag[key.clone()]) {
            return Some((value..at, key, start..at + 1));
        }
        at += 1;
    }
}

// Insertion and replacement allocate image and preview relationships together.
#[inline(never)]
pub(super) fn install(
    candidate: &mut litchi_opc::OpcPackage,
    owner: &PackURI,
    preferred: PackURI,
    resource: Option<&crate::media_parts::Resource>,
    conformance: crate::media_parts::Conformance,
) -> Result<(String, Option<String>)> {
    let part_name = if let Some(resource) = resource {
        let name = available_transfer_name(&preferred, &transfer_reservations(candidate))?;
        candidate.try_add_part(Box::new(BlobPart::new(
            name.clone(),
            resource.content_type.clone(),
            resource.data.as_slice().to_vec(),
        )))?;
        name
    } else {
        preferred
    };
    let target = part_name.relative_ref(owner.base_uri());
    let relationship_id = candidate
        .get_part_mut(owner)?
        .relate_to(&target, conformance_image_relationship(conformance));
    let svg = candidate.get_part(&part_name)?.content_type() == litchi_ooxml_common::picture::SVG;
    let preview = preview(candidate, owner, conformance, svg)?;
    Ok((relationship_id, preview))
}

impl Edit {
    pub(super) fn picture_name(&self, resource: &crate::media_parts::Resource) -> Result<PackURI> {
        if resource.data.is_empty() {
            return Err(invalid(
                "opened-presentation picture resource cannot be empty",
            ));
        }
        let max_patch_bytes = self.source_ref()?.limits.max_patch_bytes();
        if resource.data.len() > max_patch_bytes {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::PatchBytes,
                observed: resource.data.len(),
                maximum: max_patch_bytes,
            });
        }
        if !resource.content_type.starts_with("image/") {
            return Err(invalid(
                "opened-presentation picture resource must use an image content type",
            ));
        }
        let preferred = PackURI::new(&resource.part_name)
            .map_err(|_error| invalid("opened-presentation resource part name is invalid"))?;
        if !preferred.as_str().starts_with("/ppt/media/") {
            return Err(invalid(
                "opened-presentation picture resource must use a /ppt/media/ part name",
            ));
        }
        Ok(preferred)
    }

    /// Add a picture referencing an image already stored in this presentation.
    ///
    /// # Errors
    ///
    /// Returns an error for missing or non-image media, an invalid frame,
    /// or a slide that does not admit the new picture.
    pub fn add_picture_from_part(
        &mut self,
        slide: usize,
        name: &str,
        image: &PackURI,
        bounds: (i64, i64, i64, i64),
    ) -> Result<u32> {
        let selected = self.drawing_part(slide.into())?;
        super::validate_bounds(bounds, "picture")?;
        super::validate_shape_text(name, self.source_ref()?.limits, "picture name")?;
        let part = self.working.get_part(image)?;
        if !image.as_str().starts_with("/ppt/media/")
            || !part.content_type().starts_with("image/")
            || part.payload_len()? == 0
        {
            return Err(invalid("the referenced part must be an embedded image"));
        }
        self.insert_picture(selected, name, image.clone(), None, bounds)
    }

    /// Replace the image a picture shows: the picture's `a:blip@r:embed`
    /// points at a new image part holding `resource`, and the old
    /// relationship and image part are removed when nothing else uses them.
    /// Returns whether the slide changed; the picture's current bytes are an
    /// exact no-op. Media posters are refused.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide or shape, a shape that is not a
    /// picture, a picture without an embedded image, invalid resource
    /// metadata, empty or oversized data, or markup-compatibility content. A
    /// failure leaves the edit unchanged.
    pub fn set_picture_image<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        resource: &crate::media_parts::Resource,
    ) -> Result<bool> {
        let selected = self.resolve_slide(slide.into())?;
        let preferred = self.picture_name(resource)?;
        let key = shape.into();
        let owner = self.working.get_part(&selected.part_name)?;
        let xml = owner.blob();
        let shape_limits = self.semantic_limits().shape();
        let scene = crate::shape::Scene::read(xml, shape_limits)?;
        let targets = crate::opened::mixed::Targets::new(&scene, xml)?;
        let picture = targets.direct(scene.shape(key)?, "set_picture_image")?;
        if !matches!(picture, crate::shape::Shape::Picture(_)) {
            return Err(invalid("the selected shape is not a picture"));
        }
        if crate::media_parts::summary(picture)?.is_some() {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedTarget,
                "set_picture_image",
                "a media picture's poster is not replaced as a picture image",
            ));
        }
        let span = picture.common().span()?.range(xml.len())?;
        let blip = crate::opened::property_guard::picture_source(xml, span)?;
        let same = |id: Option<&str>, bytes: &[u8]| {
            id.and_then(|id| owner.rels().get(id))
                .filter(|rel| !rel.is_external())
                .and_then(|rel| rel.target_partname().ok())
                .and_then(|name| self.working.get_part(&name).ok())
                .is_some_and(|part| part.blob() == bytes)
        };
        let svg = resource.content_type == litchi_ooxml_common::picture::SVG;
        if if svg {
            same(blip.svg(), resource.data.as_slice())
        } else {
            blip.svg().is_none() && same(blip.raster(), resource.data.as_slice())
        } {
            return Ok(false);
        }
        let conformance = crate::media_parts::edit_conformance(
            xml,
            self.semantic_limits().media_parts(),
            self.working.read_limits(),
        )?;
        let mut candidate = self.working.clone();
        let (new_id, preview) = install(
            &mut candidate,
            &selected.part_name,
            preferred,
            Some(resource),
            conformance,
        )?;
        let raster = preview.as_deref().unwrap_or(&new_id);
        let vector = svg.then_some(new_id.as_str());
        let next = blip.replace(
            xml,
            raster,
            vector,
            conformance == crate::media_parts::Conformance::Strict,
        );
        let staged = crate::shape::Scene::read(&next, shape_limits)?;
        if staged.len() != scene.len()
            || scene
                .iter()
                .zip(staged.iter())
                .any(|(left, right)| left.id() != right.id())
        {
            return Err(invalid("the picture image edit did not round-trip"));
        }
        // The published picture must display the new relationship.
        let published = crate::opened::mixed::Targets::new(&staged, &next)?
            .direct(staged.shape(key)?, "set_picture_image")?
            .span()?
            .range(next.len())?;
        let check = crate::opened::property_guard::picture_source(&next, published)?;
        if check.raster() != Some(raster) || check.svg() != vector {
            return Err(invalid("the picture image edit did not round-trip"));
        }
        let owner = candidate.get_part_mut(&selected.part_name)?;
        // Only these two references could have disappeared. Check the
        // updated slide for other users without scanning the old slide again.
        let mut replaced = [blip.raster(), blip.svg()]
            .into_iter()
            .flatten()
            .map(str::to_owned);
        let roots = super::picture_fill::retire_images(owner, &[], &next, &mut replaced)?;
        owner.set_blob(next);
        remove_unreferenced_dependencies(&mut candidate, roots)?;
        self.working = candidate;
        self.note_scene_read(&selected.part_name);
        Ok(true)
    }

    /// Set (`Some`) or remove (`None`) the alternative text (`p:cNvPr@descr`)
    /// of a shape-tree element of a slide. Returns whether the slide
    /// changed; an equal description is an exact no-op.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide or shape, a description with a
    /// character XML cannot carry or over 64 KiB, or markup-compatibility
    /// content.
    pub fn set_shape_description<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        description: Option<&str>,
    ) -> Result<bool> {
        let selected = self.drawing_part(slide.into())?;
        if let Some(description) = description {
            if description.len() > MAX_DESCRIPTION_BYTES {
                return Err(invalid("opened-presentation description is too long"));
            }
            if !description.chars().all(super::is_xml_char) {
                return Err(invalid(
                    "opened-presentation description contains an invalid XML character",
                ));
            }
        }
        let key = shape.into();
        let owner = self.working.get_part(&selected.part_name)?;
        let xml = owner.blob();
        let shape_limits = self.semantic_limits().shape();
        let scene = crate::shape::Scene::read(xml, shape_limits)?;
        let targets = crate::opened::mixed::Targets::new(&scene, xml)?;
        let target = targets.direct(scene.shape(key)?, "set_shape_description")?;
        if target.description()?.as_deref() == description {
            return Ok(false);
        }
        let tag = target
            .common()
            .non_visual_span()
            .ok_or_else(|| invalid("the shape has no p:cNvPr"))?
            .range(xml.len())?;
        crate::opened::property_guard::identity(
            xml,
            target.common().span()?.range(xml.len())?,
            tag.clone(),
        )?;
        let raw = &xml[tag.clone()];
        let current = unqualified_attribute(raw, b"descr");
        let rewritten = match (current, description) {
            (Some((value, _, _)), Some(description)) => {
                let mut out = raw[..value.start].to_vec();
                out.extend_from_slice(escape_attribute(description).as_bytes());
                out.extend_from_slice(&raw[value.end..]);
                out
            },
            (Some((_, _, whole)), None) => {
                // Drop ` descr="…"` with the whitespace before it.
                let mut start = whole.start;
                while start > 0 && raw[start - 1].is_ascii_whitespace() {
                    start -= 1;
                }
                let mut out = raw[..start].to_vec();
                out.extend_from_slice(&raw[whole.end..]);
                out
            },
            (None, Some(description)) => {
                let close = if raw.ends_with(b"/>") {
                    raw.len() - 2
                } else {
                    raw.len() - 1
                };
                let mut out = raw[..close].to_vec();
                out.extend_from_slice(b" descr=\"");
                out.extend_from_slice(escape_attribute(description).as_bytes());
                out.push(b'"');
                out.extend_from_slice(&raw[close..]);
                out
            },
            (None, None) => return Ok(false),
        };
        let mut next = Vec::with_capacity(xml.len() + rewritten.len());
        next.extend_from_slice(&xml[..tag.start]);
        next.extend_from_slice(&rewritten);
        next.extend_from_slice(&xml[tag.end..]);
        let staged = crate::shape::Scene::read(&next, shape_limits)?;
        if staged.len() != scene.len()
            || staged.shape(key)?.description()?.as_deref() != description
            || scene
                .iter()
                .zip(staged.iter())
                .any(|(left, right)| left.id() != right.id())
        {
            return Err(invalid("the shape description edit did not round-trip"));
        }
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(next);
        self.note_scene_read(&selected.part_name);
        Ok(true)
    }

    /// Rename a shape-tree element of a slide (`p:cNvPr@name`). Returns whether the slide changed; an equal name is an exact
    /// no-op.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide or shape, an empty name, a name
    /// with a character XML cannot carry or over 64 KiB, or
    /// markup-compatibility content.
    pub fn set_shape_name<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        name: &str,
    ) -> Result<bool> {
        let selected = self.drawing_part(slide.into())?;
        if name.is_empty()
            || name.len() > MAX_DESCRIPTION_BYTES
            || !name.chars().all(super::is_xml_char)
        {
            return Err(invalid("opened-presentation shape name is invalid"));
        }
        let key = shape.into();
        let owner = self.working.get_part(&selected.part_name)?;
        let xml = owner.blob();
        let shape_limits = self.semantic_limits().shape();
        let scene = crate::shape::Scene::read(xml, shape_limits)?;
        let targets = crate::opened::mixed::Targets::new(&scene, xml)?;
        let target = targets.direct(scene.shape(key)?, "set_shape_name")?;
        if target.name() == Some(name) {
            return Ok(false);
        }
        let tag = target
            .common()
            .non_visual_span()
            .ok_or_else(|| invalid("the shape has no p:cNvPr"))?
            .range(xml.len())?;
        crate::opened::property_guard::identity(
            xml,
            target.common().span()?.range(xml.len())?,
            tag.clone(),
        )?;
        let raw = &xml[tag.clone()];
        let escaped = escape_attribute(name);
        let rewritten = match unqualified_attribute(raw, b"name") {
            Some((value, _, _)) => {
                let mut out = raw[..value.start].to_vec();
                out.extend_from_slice(escaped.as_bytes());
                out.extend_from_slice(&raw[value.end..]);
                out
            },
            None => {
                let close = if raw.ends_with(b"/>") {
                    raw.len() - 2
                } else {
                    raw.len() - 1
                };
                let mut out = raw[..close].to_vec();
                out.extend_from_slice(b" name=\"");
                out.extend_from_slice(escaped.as_bytes());
                out.push(b'"');
                out.extend_from_slice(&raw[close..]);
                out
            },
        };
        let mut next = Vec::with_capacity(xml.len() + rewritten.len());
        next.extend_from_slice(&xml[..tag.start]);
        next.extend_from_slice(&rewritten);
        next.extend_from_slice(&xml[tag.end..]);
        let staged = crate::shape::Scene::read(&next, shape_limits)?;
        if staged.len() != scene.len()
            || staged.shape(key)?.name() != Some(name)
            || scene
                .iter()
                .zip(staged.iter())
                .any(|(left, right)| left.id() != right.id())
        {
            return Err(invalid("the shape name edit did not round-trip"));
        }
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(next);
        self.note_scene_read(&selected.part_name);
        Ok(true)
    }
}

/// A new SVG can share the same transparent preview as earlier ones.
pub(super) fn preview(
    package: &mut litchi_opc::OpcPackage,
    owner: &PackURI,
    conformance: crate::media_parts::Conformance,
    svg: bool,
) -> Result<Option<String>> {
    if !svg {
        return Ok(None);
    }
    let name = super::picture_fill::embed_image(
        package,
        litchi_ooxml_common::picture::TRANSPARENT_PNG,
        Some(&crate::ImageFormat::Png),
    )?;
    Ok(Some(package.get_part_mut(owner)?.relate_to(
        &name.relative_ref(owner.base_uri()),
        conformance_image_relationship(conformance),
    )))
}
