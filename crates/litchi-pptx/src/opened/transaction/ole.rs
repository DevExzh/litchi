//! Embedded files in slide graphic frames. Only internal object and package
//! relationships are editable. Parts shared by other frames are never overwritten.
use litchi_drawingml::lexical::escape_attribute;
use litchi_ooxml_common::embedded::{self, ObjectContent};
use litchi_opc::{BlobPart, OpcPackage, PackURI, constants::relationship_type as rt};

use super::{
    Edit, conformance_image_relationship, conformance_namespaces, free_part_name, invalid,
    remove_unreferenced_dependencies, shape_relationship_ids, splice::Splice, validate_bounds,
    validate_shape_text,
};
use crate::media_parts::{Conformance, Resource};
use crate::shape::math::ole;
use crate::{Error, Result};
use std::ops::Range;

/// Changes to an OLE frame and its embedded file, staged together.
#[derive(Debug, Default)]
pub struct OleFrameChange<'a> {
    /// Drawing name.
    pub name: Option<&'a str>,
    /// Alternative text. Use `Some(None)` to clear it.
    pub description: Option<Option<&'a str>>,
    /// Local x, y, width and height in EMUs. Omitted axes retain their values.
    pub axes: [Option<i64>; 4],
    /// Replacement file.
    pub content: Option<&'a ObjectContent>,
    /// Program identifier.
    pub prog_id: Option<&'a str>,
    /// Replacement image.
    pub preview: Option<&'a Resource>,
}

fn refused(key: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedProperty,
        key,
        "the selected OLE frame cannot safely store this property",
    )
}

/// Change an unqualified attribute, leaving the rest of the tag as written.
fn attribute(splice: &mut Splice, xml: &[u8], tag: &Range<usize>, key: &str, text: Option<&str>) {
    let raw = &xml[tag.clone()];
    match (
        super::picture::unqualified_attribute(raw, key.as_bytes()),
        text,
    ) {
        (Some((value, _, _)), Some(text)) => splice.replace(
            tag.start + value.start..tag.start + value.end,
            escape_attribute(text),
        ),
        (Some((_, _, span)), None) => {
            splice.replace(tag.start + span.start..tag.start + span.end, "")
        },
        (None, Some(text)) => {
            let pos = tag.end - if raw.ends_with(b"/>") { 2 } else { 1 };
            splice.replace(pos..pos, format!(r#" {key}="{}""#, escape_attribute(text)));
        },
        (None, None) => {},
    }
}

impl OleFrameChange<'_> {
    fn frame(
        &self,
        xml: &[u8],
        site: &ole::FrameSite,
        frame: crate::shape::Shape<'_>,
        splice: &mut Splice,
    ) -> Result<()> {
        if let Some(name) = self.name
            && frame.name() != Some(name)
        {
            let tag = site.identity_tag.as_ref().ok_or_else(|| refused("name"))?;
            attribute(splice, xml, tag, "name", Some(name));
        }
        if let Some(alt) = self.description
            && frame.description()?.as_deref() != alt
        {
            let tag = site.identity_tag.as_ref().ok_or_else(|| refused("alt"))?;
            attribute(splice, xml, tag, "descr", alt);
        }
        // PowerPoint synchronizes each edited coordinate with the picture.
        // imgW and imgH retain the object's intrinsic size.
        for (axis, tags, key, wire) in [
            (0, &site.offset_tags, b"x".as_slice(), "x"),
            (1, &site.offset_tags, b"y", "y"),
            (2, &site.extent_tags, b"cx", "width"),
            (3, &site.extent_tags, b"cy", "height"),
        ] {
            let Some(value) = self.axes[axis] else {
                continue;
            };
            if frame.bounds().is_none() || tags.is_empty() {
                return Err(refused(wire));
            }
            if !(litchi_drawingml::coordinate::MIN_EMU..=litchi_drawingml::coordinate::MAX_EMU)
                .contains(&value)
                || (axis >= 2 && value <= 0)
            {
                return Err(invalid("invalid OLE frame coordinate"));
            }
            for tag in tags {
                let span = super::picture::unqualified_value(&xml[tag.clone()], key)
                    .ok_or_else(|| refused(wire))?;
                let range = tag.start + span.start..tag.start + span.end;
                let current = std::str::from_utf8(&xml[range.clone()])
                    .ok()
                    .and_then(|v| quick_xml::escape::unescape(v).ok())
                    .and_then(|v| v.trim().parse::<i64>().ok());
                if current != Some(value) {
                    splice.replace(range, value.to_string());
                }
            }
        }
        Ok(())
    }
}

pub(super) struct Frame<'a> {
    pub(super) name: &'a str,
    pub(super) preview_id: u32,
    pub(super) alt: Option<&'a str>,
    pub(super) label: &'a str,
    pub(super) bounds: (i64, i64, i64, i64),
    pub(super) prog_id: &'a str,
}

impl Frame<'_> {
    pub(super) fn xml(
        &self,
        shape_id: u32,
        object_id: &str,
        image_id: &str,
        conformance: Conformance,
    ) -> String {
        let (pml, dml, rel) = conformance_namespaces(conformance);
        let uri = match conformance {
            Conformance::Strict => ole::STRICT_OLE_URI,
            Conformance::Transitional => ole::OLE_URI,
        };
        let (x, y, cx, cy) = self.bounds;
        format!(
            concat!(
                r#"<p:graphicFrame xmlns:p="{pml}" xmlns:a="{dml}" xmlns:r="{rel}">"#,
                r#"<p:nvGraphicFramePr><p:cNvPr id="{id}" name="{name}"{alt}/><p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>"#,
                r#"<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></p:xfrm>"#,
                r#"<a:graphic><a:graphicData uri="{uri}">"#,
                r#"<p:oleObj name="{label}" r:id="{object_id}" imgW="{cx}" imgH="{cy}" progId="{prog_id}"><p:embed/>"#,
                "{preview}",
                "</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>",
            ),
            pml = pml,
            dml = dml,
            rel = rel,
            id = shape_id,
            name = escape_attribute(self.name),
            alt = self.alt.map_or_else(String::new, |alt| format!(
                r#" descr="{}""#,
                escape_attribute(alt)
            )),
            x = x,
            y = y,
            cx = cx,
            cy = cy,
            uri = uri,
            object_id = object_id,
            preview = picture_xml(self.bounds, self.name, image_id, self.preview_id, None, ""),
            prog_id = self.prog_id,
            label = self.label,
        )
    }
}
pub(super) fn picture_xml(
    (x, y, cx, cy): (i64, i64, i64, i64),
    name: &str,
    image_id: &str,
    preview_id: u32,
    standalone: Option<Conformance>,
    description: &str,
) -> String {
    let bindings = standalone.map_or_else(String::new, |kind| {
        let (pml, dml, rel) = conformance_namespaces(kind);
        format!(r#" xmlns:p="{pml}" xmlns:a="{dml}" xmlns:r="{rel}""#)
    });
    format!(
        concat!(
            r#"<p:pic{bindings}><p:nvPicPr><p:cNvPr id="{preview_id}" name="{name}"{description}/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>"#,
            r#"<p:blipFill><a:blip r:embed="{image_id}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>"#,
            r#"<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#,
        ),
        preview_id = preview_id,
        description = description,
        bindings = bindings,
        name = escape_attribute(name),
        image_id = image_id,
        x = x,
        y = y,
        cx = cx,
        cy = cy
    )
}

fn relationship(conformance: Conformance, content: &ObjectContent) -> &'static str {
    // PowerPoint dispatches on the container. Password-protected OOXML
    // files have compound storage even though their name and MIME type stay.
    let package = content
        .bytes()
        .starts_with(litchi_core::detection::utils::ZIP_SIGNATURE);
    match (conformance, package) {
        (Conformance::Strict, true) => rt::STRICT_PACKAGE,
        (Conformance::Strict, false) => rt::STRICT_OLE_OBJECT,
        (_, true) => rt::PACKAGE,
        (_, false) => rt::OLE_OBJECT,
    }
}

fn attach(
    package: &mut OpcPackage,
    slide: &PackURI,
    prefix: &str,
    extension: &str,
    mime: &str,
    bytes: &[u8],
    kind: &str,
) -> Result<String> {
    let name = free_part_name(package, prefix, &format!(".{extension}"))?;
    package.try_add_part(Box::new(BlobPart::new(
        name.clone(),
        mime.to_owned(),
        bytes.to_vec(),
    )))?;
    Ok(package
        .get_part_mut(slide)?
        .relate_to(&name.relative_ref(slide.base_uri()), kind))
}

fn attach_file(
    package: &mut OpcPackage,
    slide: &PackURI,
    content: &ObjectContent,
    conformance: Conformance,
) -> Result<String> {
    attach(
        package,
        slide,
        &format!("/ppt/embeddings/{}", content.stem()),
        content.extension(),
        content.content_type(),
        content.bytes(),
        relationship(conformance, content),
    )
}

fn preview_data(preview: Option<&Resource>) -> Result<(&str, &str, &[u8])> {
    let Some(image) = preview else {
        return Ok(("png", "image/png", embedded::PLACEHOLDER));
    };
    let extension = image.part_name.rsplit_once('.').map_or("", |(_, ext)| ext);
    if image.data.is_empty()
        || !image.content_type.starts_with("image/")
        || !ObjectContent::accepts_content_type(&image.content_type)
        || !ObjectContent::accepts_extension(extension)
    {
        return Err(invalid("invalid OLE preview image"));
    }
    Ok((extension, &image.content_type, image.data.as_slice()))
}

fn next_drawing_id(xml: &[u8], count: u32) -> Result<u32> {
    super::max_shape_reference_id(xml)?
        .unwrap_or(1)
        .checked_add(count)
        .ok_or_else(crate::opened::mixed::exhausted)
}

impl Edit {
    fn check_embedding(
        &self,
        content: Option<&ObjectContent>,
        prog_id: Option<&str>,
        preview: Option<&Resource>,
    ) -> Result<()> {
        if prog_id.is_some_and(|id| !embedded::is_prog_id(id))
            || content.is_some_and(|file| !file.is_valid() || file.bytes().is_empty())
        {
            return Err(invalid("invalid embedded file or ProgID"));
        }
        let maximum = self.source_ref()?.limits.max_patch_bytes();
        let observed = content
            .map_or(0, |file| file.bytes().len())
            .saturating_add(preview_data(preview)?.2.len());
        if observed > maximum {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::PatchBytes,
                observed,
                maximum,
            });
        }
        Ok(())
    }

    /// Append an embedded file and its picture to a slide. Returns the
    /// drawing ID and its zero-based position among top-level OLE frames.
    ///
    /// # Errors
    /// Refuses invalid part metadata, empty content, invalid frame dimensions
    /// and edits that exceed the package limits.
    #[allow(
        clippy::too_many_arguments,
        reason = "the frame and its two embedded parts are staged together"
    )]
    pub fn add_embedded_object(
        &mut self,
        slide: usize,
        name: &str,
        alt: Option<&str>,
        bounds: (i64, i64, i64, i64),
        content: &ObjectContent,
        prog_id: &str,
        preview: Option<&Resource>,
    ) -> Result<(u32, usize)> {
        let slide = self.resolve_slide(slide.into())?.part_name;
        self.check_embedding(Some(content), Some(prog_id), preview)?;
        validate_bounds(bounds, "ole")?;
        validate_shape_text(name, self.source_ref()?.limits, "object name")?;
        if let Some(alt) = alt {
            validate_shape_text(alt, self.source_ref()?.limits, "object description")?;
        }
        let xml = self.working.get_part(&slide)?.blob();
        let limits = self.semantic_limits().shape();
        let scene = crate::shape::Scene::read(xml, limits)?;
        // Removal proves uniqueness across the raw tree, including the
        // hidden preview. Keep the frame highest for later visible shapes.
        let shape_id = next_drawing_id(xml, 2)?;
        let ordinal = scene
            .roots()
            .filter(|shape| matches!(shape, crate::shape::Shape::Ole(_)))
            .count();
        let conformance = crate::media_parts::edit_conformance(
            xml,
            self.semantic_limits().media_parts(),
            self.working.read_limits(),
        )?;
        let mut candidate = self.working.clone();
        let object = attach_file(&mut candidate, &slide, content, conformance)?;
        let (ext, mime, bytes) = preview_data(preview)?;
        let image = attach(
            &mut candidate,
            &slide,
            "/ppt/media/image",
            ext,
            mime,
            bytes,
            conformance_image_relationship(conformance),
        )?;
        let frame = Frame {
            preview_id: shape_id - 1,
            name,
            alt,
            label: prog_id,
            bounds,
            prog_id,
        }
        .xml(shape_id, &object, &image, conformance);
        let next = crate::opened::xml::append_shape_with_limit(
            xml,
            frame.as_bytes(),
            limits.output_bytes(),
        )?;
        super::ensure_shape_id(&next, shape_id, "ole", limits)?;
        candidate.get_part_mut(&slide)?.set_blob(next);
        self.working = candidate;
        self.note_scene_read(&slide);
        Ok((shape_id, ordinal))
    }

    /// Replace a frame's embedded file, ProgID or picture. Replacing the
    /// file resets a stale picture to the neutral preview unless supplied.
    ///
    /// # Errors
    /// Refuses links, controls, ambiguous frames and invalid content.
    pub fn set_embedded_object(
        &mut self,
        slide: usize,
        shape: litchi_core::Position,
        content: Option<&ObjectContent>,
        prog_id: Option<&str>,
        preview: Option<&Resource>,
    ) -> Result<bool> {
        self.set_ole_frame(
            slide,
            shape,
            &OleFrameChange {
                content,
                prog_id,
                preview,
                ..Default::default()
            },
        )
    }

    /// Update the frame and the embedded file in one slide XML edit.
    /// A linked object may be moved without following its link.
    ///
    /// # Errors
    /// Refuses an ambiguous frame, invalid values or a payload change
    /// without an internal embedding.
    pub fn set_ole_frame(
        &mut self,
        slide: usize,
        shape: litchi_core::Position,
        change: &OleFrameChange<'_>,
    ) -> Result<bool> {
        let slide = self.resolve_slide(slide.into())?.part_name;
        let OleFrameChange {
            content,
            prog_id,
            preview,
            ..
        } = *change;
        let payload = content.is_some() || prog_id.is_some() || preview.is_some();
        if payload {
            self.check_embedding(content, prog_id, preview)?;
        }
        if change.name == Some("") {
            return Err(invalid("an object name cannot be empty"));
        }
        for text in [change.name, change.description.flatten()]
            .into_iter()
            .flatten()
        {
            validate_shape_text(text, self.source_ref()?.limits, "OLE frame")?;
        }
        let owner = self.working.get_part(&slide)?;
        let xml = owner.blob();
        let limits = self.semantic_limits().shape();
        let scene = crate::shape::Scene::read(xml, limits)?;
        let unsupported = || refused("object");
        let frame = scene.shape(shape.get())?;
        let sites = ole::frames(xml, false)?;
        let mut frames = sites.iter().filter(|site| site.shape_id == frame.id());
        let site = frames.next().ok_or_else(unsupported)?;
        if frames.next().is_some() || site.in_block || !matches!(frame, crate::shape::Shape::Ole(_))
        {
            return Err(unsupported());
        }
        let mut splice = Splice::default();
        change.frame(xml, site, frame, &mut splice)?;
        if !payload {
            if splice.edits.is_empty() {
                return Ok(false);
            }
            let next = splice.apply(xml, limits.output_bytes())?;
            let checked = crate::shape::Scene::read(&next, limits)?;
            let staged = checked.shape(shape.get())?;
            if staged.id() != frame.id() || checked.len() != scene.len() {
                return Err(unsupported());
            }
            self.working.get_part_mut(&slide)?.set_blob(next);
            self.note_scene_read(&slide);
            return Ok(true);
        }
        let id = frame.id().ok_or_else(unsupported)?;
        let rid = site.relationship().ok_or_else(unsupported)?;
        let rel = owner.rels().get(rid).ok_or_else(unsupported)?;
        let target = embedded::target(owner.rels(), rid).ok_or_else(unsupported)?;
        let old = self.working.get_part(&target).map_err(|_| unsupported())?;
        if !old.rels().is_empty()
            || old.content_type().to_ascii_lowercase().contains("activex")
            || site
                .objects
                .iter()
                .any(|o| !o.embedded || o.relationship.as_ref().is_none_or(|r| r.id != rid))
        {
            return Err(unsupported());
        }
        let conformance = crate::media_parts::edit_conformance(
            xml,
            self.semantic_limits().media_parts(),
            self.working.read_limits(),
        )?;
        let content = content.filter(|file| {
            file.bytes() != old.blob()
                || file.content_type() != old.content_type()
                || relationship(conformance, file) != rel.reltype()
                || !target
                    .as_str()
                    .rsplit_once('.')
                    .is_some_and(|(_, ext)| ext.eq_ignore_ascii_case(file.extension()))
        });
        let prog_id = prog_id.filter(|value| {
            site.objects
                .iter()
                .any(|o| o.prog_id.as_deref() != Some(*value))
        });
        let mut candidate = self.working.clone();

        let mut spids = Vec::new();
        let mut retired = Vec::new();
        if let Some(id) = prog_id {
            for obj in &site.objects {
                attribute(&mut splice, xml, &obj.tag, "progId", Some(id));
            }
        }
        if content.is_some() || preview.is_some() {
            // PowerPoint also stores a VML choice alongside the picture
            // fallback. Both branches must open the same file.
            let obj = match site.objects.as_slice() {
                [obj] if obj.branch == ole::Branch::Direct => obj,
                [choice, fallback]
                    if choice.branch == ole::Branch::Choice
                        && fallback.branch == ole::Branch::Fallback
                        && choice.blips.is_empty() =>
                {
                    fallback
                },
                _ => return Err(unsupported()),
            };
            if let Some(file) = content {
                let new_id = attach_file(&mut candidate, &slide, file, conformance)?;
                for branch in &site.objects {
                    let attr = branch.relationship.as_ref().ok_or_else(unsupported)?;
                    replace_relation(&mut splice, xml, &branch.tag, &attr.key, &new_id)?;
                }
                retired.push(rid);
            }
            let (ext, mime, bytes) = preview_data(preview)?;
            let previous = match obj.blips.as_slice() {
                [(tag, Some(reference))] => {
                    let rel = owner.rels().get(&reference.id).ok_or_else(unsupported)?;
                    if rel.is_external()
                        || rel.reltype() != conformance_image_relationship(conformance)
                    {
                        return Err(unsupported());
                    }
                    let part = self
                        .working
                        .get_part(&rel.target_partname()?)
                        .map_err(|_| unsupported())?;
                    Some((tag, reference, part))
                },
                [] if memchr::memmem::find(&xml[obj.element.clone()], b":pic").is_none() => None,
                _ => return Err(unsupported()),
            };
            let redraw = previous
                .is_none_or(|(_, _, part)| part.content_type() != mime || part.blob() != bytes);
            if content.is_some() || redraw {
                spids = site.spids();
                for branch in &site.objects {
                    if let Some((_, _, span)) =
                        super::picture::unqualified_attribute(&xml[branch.tag.clone()], b"spid")
                    {
                        splice.replace(
                            branch.tag.start + span.start..branch.tag.start + span.end,
                            "",
                        );
                    }
                }
            }
            if redraw {
                let new_id = attach(
                    &mut candidate,
                    &slide,
                    "/ppt/media/image",
                    ext,
                    mime,
                    bytes,
                    conformance_image_relationship(conformance),
                )?;
                if let Some((tag, reference, _)) = previous {
                    replace_relation(&mut splice, xml, tag, &reference.key, &new_id)?;
                    retired.push(reference.id.as_str());
                } else {
                    let (x, y) = site.offset.unwrap_or_default();
                    let (cx, cy) = site.extent.ok_or_else(unsupported)?;
                    let [left, top, width, height] = change.axes;
                    let bounds = (
                        left.unwrap_or(x),
                        top.unwrap_or(y),
                        width.unwrap_or(cx),
                        height.unwrap_or(cy),
                    );
                    let close = memchr::memrchr(b'<', &xml[obj.element.clone()])
                        .ok_or_else(unsupported)?
                        + obj.element.start;
                    splice.replace(
                        close..close,
                        picture_xml(
                            bounds,
                            "",
                            &new_id,
                            next_drawing_id(xml, 1)?,
                            Some(conformance),
                            "",
                        ),
                    );
                }
            }
        }
        if splice.edits.is_empty() {
            return Ok(false);
        }
        let next = splice.apply(xml, limits.output_bytes())?;
        super::ensure_shape_id(&next, id, "ole", limits)?;
        let retained = shape_relationship_ids(&next, owner.rels())?;
        let mut roots =
            super::ole_cleanup::release_vml_shapes(&mut candidate, &slide, &next, &spids)?;
        let updated = candidate.get_part_mut(&slide)?;
        for id in retired {
            if !retained.contains(id)
                && let Some(rel) = updated.rels_mut().remove(id)
            {
                roots.push(rel.target_partname()?);
            }
        }
        updated.set_blob(next);
        remove_unreferenced_dependencies(&mut candidate, roots)?;
        super::ole_cleanup::drop_unused_defaults(&self.working, &mut candidate)?;
        self.working = candidate;
        self.note_scene_read(&slide);
        Ok(true)
    }
}

fn replace_relation(
    splice: &mut Splice,
    xml: &[u8],
    tag: &Range<usize>,
    key: &[u8],
    id: &str,
) -> Result<()> {
    let span = super::picture::unqualified_value(&xml[tag.clone()], key)
        .ok_or_else(|| invalid("missing OLE relationship"))?;
    splice.replace(tag.start + span.start..tag.start + span.end, id);
    Ok(())
}
