//! Edit a slide zoom and its linked fallback in one package transaction.
use super::{Edit, Working, invalid, links::escape_attribute, model3d, picture::unqualified_value};
use crate::{
    Error, Result,
    opened::xml,
    shape::zoom::{
        Change,
        frame::{self, Site, Tag},
    },
};
use litchi_opc::{BlobPart, PackURI, constants::relationship_type as rt};
use std::collections::BTreeSet;
use std::ops::Range;

fn refused(key: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        key,
        "only an unambiguous slide zoom with a linked picture fallback can be edited",
    )
}

fn preview(package: &mut Working, owner: &PackURI, rel: &str) -> Result<String> {
    // Shared neutral light-gray PNG.
    static PNG: &[u8] = &[
        137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 0,
        0, 0, 0, 58, 126, 155, 85, 0, 0, 0, 10, 73, 68, 65, 84, 120, 156, 99, 184, 13, 0, 0, 221,
        0, 220, 18, 170, 38, 233, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130,
    ];
    let mut index = 1;
    let name = loop {
        let name = PackURI::new(format!("/ppt/media/zoom{index}.png")).map_err(Error::Uri)?;
        if package.part_metadata(&name).is_none() {
            package.try_add_part(Box::new(BlobPart::new(
                name.clone(),
                "image/png".into(),
                PNG.to_vec(),
            )))?;
            break name;
        }
        if package.get_part(&name)?.blob() == PNG {
            break name;
        }
        index += 1;
    };
    Ok(package
        .get_part_mut(owner)?
        .relate_to(&name.relative_ref(owner.base_uri()), rel))
}

struct Jump {
    id: u32,
    creation: u32,
    rel: String,
}

fn render(change: &Change, id: u32, jump: &Jump, image: &str, ns: (&str, &str, &str)) -> String {
    let (p, a, r) = ns;
    let [x, y, w, h] = change.bounds.map(Option::unwrap_or_default);
    let name = change
        .name
        .as_deref()
        .map(escape_attribute)
        .unwrap_or_else(|| format!("Slide Zoom {id}"));
    let target = jump.id;
    let creation = jump.creation;
    let rid = escape_attribute(&jump.rel);
    let image = escape_attribute(image);
    let dur = change.transition_ms.unwrap_or(1000);
    let back = u8::from(change.return_to_parent.unwrap_or(true));
    let guid = crate::presentation_properties::metadata::new_guid();
    let rect = format!(r#"<a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/>"#);
    let geom = r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#;
    let fill = format!(r#"<a:blip r:embed="{image}"/><a:stretch><a:fillRect/></a:stretch>"#);
    let slide = frame::SLIDE_NS;
    let main = frame::MAIN;
    format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p="{p}" xmlns:a="{a}" xmlns:r="{r}"><mc:Choice xmlns:pslz="{slide}" xmlns:p166="{main}" Requires="pslz"><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{id}" name="{name}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>{rect}</p:xfrm><a:graphic><a:graphicData uri="{slide}"><pslz:sldZm><pslz:sldZmObj sldId="{target}" cId="{creation}"><pslz:zmPr id="{guid}" returnToParent="{back}" transitionDur="{dur}"><p166:blipFill>{fill}</p166:blipFill><p166:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>{geom}</p166:spPr></pslz:zmPr></pslz:sldZmObj></pslz:sldZm></a:graphicData></a:graphic></p:graphicFrame></mc:Choice><mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="{id}" name="{name}"><a:hlinkClick r:id="{rid}" action="ppaction://hlinksldjump"/></p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>{fill}</p:blipFill><p:spPr><a:xfrm>{rect}</a:xfrm>{geom}</p:spPr></p:pic></mc:Fallback></mc:AlternateContent>"#
    )
}

// The copy plan already points a self-link in the fallback at the new
// slide. Mirror that change in the frame without changing other jumps.
pub(in crate::opened) fn remap_self(
    xml: Vec<u8>,
    old: u32,
    id: u32,
    creation: u32,
) -> Result<Vec<u8>> {
    let mut edits = Vec::new();
    frame::scan(&xml, &mut |site| {
        if site.frame.target == Some(old) && !site.ambiguous {
            let tag = site
                .tags
                .iter()
                .find(|(tag, _)| *tag == Tag::Object)
                .ok_or_else(|| refused("target"))?;
            for (key, value) in [(b"sldId".as_slice(), id), (b"cId".as_slice(), creation)] {
                if let Some(span) = unqualified_value(&xml[tag.1.clone()], key) {
                    edits.push((
                        tag.1.start + span.start..tag.1.start + span.end,
                        value.to_string().into_bytes(),
                    ));
                }
            }
        }
        Ok(())
    })?;
    if edits.is_empty() {
        Ok(xml)
    } else {
        super::action_extras::splice(&xml, edits)
    }
}

fn patch(
    xml: &[u8],
    site: &Site,
    change: &Change,
    jump: Option<&Jump>,
    image: Option<&str>,
    model: Option<(&crate::model3d::Change, Option<(&str, crate::model3d::Fit)>)>,
    edits: &mut Vec<(Range<usize>, Vec<u8>)>,
) -> Result<()> {
    use Tag::*;
    let refused = |key| {
        if model.is_some() {
            model3d::refused(key)
        } else {
            refused(key)
        }
    };
    // Office saves a neutral orientation either as an empty rot or by
    // omitting it between scale and postTrans.
    let has_rotation = site.tags.iter().any(|(tag, _)| *tag == Rotation);
    if !has_rotation
        && let Some((change, _)) = model
        && change.rotation.iter().flatten().any(|&v| v != 0)
    {
        let at = site.rotation_at.ok_or_else(|| refused("rotation"))?;
        let [x, y, z] = change.rotation.map(Option::unwrap_or_default);
        let uri = crate::model3d::GRAPHIC_URI;
        edits.push((
            at..at,
            format!(r#"<m:rot xmlns:m="{uri}" ax="{x}" ay="{y}" az="{z}"/>"#).into_bytes(),
        ));
    }
    if let Some((change, _)) = model
        && change.alt == Some(None)
    {
        for (tag, span) in &site.tags {
            if matches!(tag, Name | PicName)
                && let Some((_, _, range)) =
                    super::picture::unqualified_attribute(&xml[span.clone()], b"descr")
            {
                edits.push((span.start + range.start..span.start + range.end, Vec::new()));
            }
        }
    }
    let mut set = |tag: Tag, key: &[u8], value: &str, prop: &'static str| -> Result<()> {
        let span = &site
            .tags
            .iter()
            .find(|(t, _)| *t == tag)
            .ok_or_else(|| refused(prop))?
            .1;
        let raw = &xml[span.clone()];
        if let Some(range) = unqualified_value(raw, key) {
            let old = litchi_drawingml::lexical::spanned_string(&raw[range.clone()])?;
            if old == value
                || (prop == "returnToParent"
                    && litchi_drawingml::lexical::boolean(&old) == Some(value == "1"))
                || (prop == "transitionDur"
                    && crate::time::Offset::parse(&old).is_ok_and(|v| v.as_str() == value))
                || (matches!(prop, "x" | "y" | "width" | "height")
                    && old.parse::<i64>().ok() == value.parse().ok())
            {
                return Ok(());
            }
            edits.push((
                span.start + range.start..span.start + range.end,
                escape_attribute(value).into_bytes(),
            ));
        } else {
            let at = span.end - if raw.ends_with(b"/>") { 2 } else { 1 };
            let name = std::str::from_utf8(key).map_err(|_| refused(prop))?;
            edits.push((
                at..at,
                format!(" {name}=\"{}\"", escape_attribute(value)).into_bytes(),
            ));
        }
        Ok(())
    };
    if let Some((model, asset)) = model {
        let [_, _, w, h] = site.frame.bounds;
        let width = change.bounds[2].unwrap_or(w);
        let height = change.bounds[3].unwrap_or(h);
        let old = site.model.as_ref().and_then(|m| m.viewport);
        if let Some(viewport) = crate::model3d::resize_viewport(old, [w, h], [width, height])? {
            set(Viewport, b"viewportSz", &viewport.to_string(), "viewportSz")?;
        }
        if let Some(Some(alt)) = &model.alt {
            set(Name, b"descr", alt, "alt")?;
            set(PicName, b"descr", alt, "alt")?;
        }
        if let Some((asset, fit)) = asset
            && site.model.as_ref().and_then(|m| m.asset.as_deref()) != Some(asset)
        {
            set(Model, &site.model_key, asset, "src")?;
            set(Units, b"n", &fit.numerator.to_string(), "src")?;
            set(Units, b"d", &fit.denominator.to_string(), "src")?;
            for (key, value) in [b"dx", b"dy", b"dz"].into_iter().zip(fit.offset) {
                set(Center, key, &value.to_string(), "src")?;
            }
            set(Position, b"z", &fit.distance.to_string(), "src")?;
        }
        for (axis, key) in [b"ax", b"ay", b"az"].iter().enumerate() {
            if has_rotation
                && let Some(angle) = model.rotation[axis]
                && site.model.as_ref().and_then(|m| m.rotation[axis]) != Some(angle)
            {
                set(Rotation, *key, &angle.to_string(), "rotation")?;
            }
        }
    }
    if let Some(image) = image {
        let prop = if model.is_some() { "preview" } else { "target" };
        for (tag, key) in [PreviewImage, PictureImage]
            .into_iter()
            .zip(&site.image_keys)
        {
            if key.is_empty() {
                return Err(refused(prop));
            }
            set(tag, key, image, prop)?;
        }
    }
    if let Some(jump) = jump {
        if site.link_key.is_empty() {
            return Err(refused("target"));
        }
        if site.frame.target != Some(jump.id) {
            set(Object, b"sldId", &jump.id.to_string(), "target")?;
        }
        if site.creation != Some(jump.creation) {
            set(Object, b"cId", &jump.creation.to_string(), "target")?;
        }
        set(Click, &site.link_key, &jump.rel, "target")?;
        set(Click, b"action", "ppaction://hlinksldjump", "target")?;
    }
    if let Some(name) = change.name.as_deref() {
        set(Name, b"name", name, "name")?;
        set(PicName, b"name", name, "name")?;
    }
    for (i, (prop, attr, tags)) in [
        ("x", "x", &[Offset, PicOffset][..]),
        ("y", "y", &[Offset, PicOffset][..]),
        ("width", "cx", &[Extent, PicExtent, InnerExtent][..]),
        ("height", "cy", &[Extent, PicExtent, InnerExtent][..]),
    ]
    .into_iter()
    .enumerate()
    {
        if let Some(value) = change.bounds[i] {
            for tag in tags {
                set(*tag, attr.as_bytes(), &value.to_string(), prop)?;
            }
        }
    }
    if let Some(back) = change.return_to_parent
        && site.frame.return_to_parent != Some(back)
    {
        set(
            Props,
            b"returnToParent",
            if back { "1" } else { "0" },
            "returnToParent",
        )?;
    }
    if let Some(dur) = change.transition_ms
        && site.frame.transition_ms != Some(dur)
    {
        set(Props, b"transitionDur", &dur.to_string(), "transitionDur")?;
    }
    Ok(())
}

impl Edit {
    /// Append new zooms in order, sharing one read and splice of the slide.
    ///
    /// # Errors
    /// Each frame needs four coordinates and an existing destination.
    pub fn append_slide_zooms(&mut self, slide: usize, changes: &[Change]) -> Result<()> {
        self.write_frames(slide, &BTreeSet::new(), changes, None)
    }

    /// Modify slide zooms by shape ID, or remove them when `change` is absent.
    ///
    /// # Errors
    /// Returns an error for invalid coordinates or targets, incomplete
    /// frames, other zoom kinds or dependencies preventing removal.
    pub fn edit_slide_zooms(
        &mut self,
        slide: usize,
        ids: &BTreeSet<u32>,
        change: Option<&Change>,
    ) -> Result<()> {
        if ids.is_empty() {
            return Ok(());
        }
        self.write_frames(slide, ids, change.map_or(&[], std::slice::from_ref), None)
    }

    pub(super) fn write_frames(
        &mut self,
        slide: usize,
        ids: &BTreeSet<u32>,
        changes: &[Change],
        models: Option<&[crate::model3d::Change]>,
    ) -> Result<()> {
        let refused = |key| {
            if models.is_some() {
                model3d::refused("model3d")
            } else {
                refused(key)
            }
        };
        self.ensure_ready()?;
        let owner = &self
            .slides
            .get(slide)
            .ok_or_else(|| invalid("missing graphic frame slide"))?
            .part_name;
        let mut candidate = self.working.clone();
        let limits = self.semantic_limits().shape();
        let source = self.working.get_part(owner)?.blob();
        let conformance = crate::media_parts::edit_conformance(
            source,
            self.semantic_limits().media_parts(),
            candidate.read_limits(),
        )?;
        let ns = super::conformance_namespaces(conformance);
        let image_rel = super::conformance_image_relationship(conformance);
        let mut jumps = std::collections::HashMap::new();
        let mut fragments = String::new();
        let mut image = String::new();
        let first = if !ids.is_empty() {
            0
        } else {
            if changes.is_empty() {
                return Ok(());
            }
            if models.is_none() {
                image = preview(&mut candidate, owner, image_rel)?;
            }
            super::max_shape_reference_id(source)?
                .unwrap_or(1)
                .checked_add(1)
                .ok_or_else(crate::opened::mixed::exhausted)?
        };
        for (ordinal, c) in changes.iter().enumerate() {
            if let Some(Some(alt)) = models.and_then(|ms| ms[ordinal].alt.as_ref()) {
                super::validate_shape_text(alt, self.source_ref()?.limits, "model3d alt")?;
            }
            if let Some(name) = c.name.as_deref() {
                super::validate_shape_text(
                    name,
                    self.source_ref()?.limits,
                    if models.is_some() { "model3d" } else { "zoom" },
                )?;
            }
            if c.bounds[2..].iter().flatten().any(|x| *x <= 0) {
                return Err(invalid("graphic frame extents must be positive"));
            }
            if let Some(index) = c.target
                && let std::collections::hash_map::Entry::Vacant(entry) = jumps.entry(index)
            {
                let dest = self
                    .slides
                    .get(index)
                    .ok_or_else(|| invalid("missing zoom target slide"))?;
                let creation = crate::change_tracking::ensure_creation(
                    &mut candidate,
                    &dest.part_name,
                    limits.output_bytes(),
                )?;
                let reltype = if matches!(conformance, crate::media_parts::Conformance::Strict) {
                    super::links::STRICT_SLIDE_REL
                } else {
                    rt::SLIDE
                };
                let rel = candidate
                    .get_part_mut(owner)?
                    .relate_to(&dest.part_name.relative_ref(owner.base_uri()), reltype);
                entry.insert(Jump {
                    id: dest.id,
                    creation,
                    rel,
                });
            }
            if ids.is_empty() {
                if c.bounds.iter().any(Option::is_none) {
                    return Err(invalid("missing graphic frame bounds"));
                }
                let shape = u32::try_from(ordinal)
                    .ok()
                    .and_then(|n| first.checked_add(n))
                    .ok_or_else(crate::opened::mixed::exhausted)?;
                if let Some(models) = models {
                    let m = &models[ordinal];
                    let src = m.src.as_ref().ok_or_else(|| invalid("missing GLB"))?;
                    let asset = model3d::attach(
                        &mut candidate,
                        owner,
                        src,
                        crate::model3d::MODEL_RELATIONSHIP,
                        None,
                    )?;
                    let preview = if let Some(p) = &m.preview {
                        model3d::attach(&mut candidate, owner, p, image_rel, None)?
                    } else {
                        preview(&mut candidate, owner, image_rel)?
                    };
                    let fit = model3d::fit(&mut self.model_fits, &candidate, owner, &asset)?;
                    fragments.push_str(&model3d::render(m, fit, shape, &asset, &preview, ns));
                } else {
                    let jump = c
                        .target
                        .and_then(|i| jumps.get(&i))
                        .ok_or_else(|| invalid("missing zoom target"))?;
                    fragments.push_str(&render(c, shape, jump, &image, ns));
                }
                if fragments.len() > limits.output_bytes() {
                    return Err(invalid("graphic frames exceed the slide output limit"));
                }
            }
        }
        let next = if !ids.is_empty() {
            let payload = candidate.get_part(owner)?.blob_arc();
            let before = payload.as_slice();
            let mut edits = Vec::new();
            let mut matched = BTreeSet::new();
            let mut growth = 0usize;
            frame::scan(before, &mut |site| {
                if !ids.contains(&site.frame.id) {
                    return Ok(());
                }
                if site.frame.kind != (if models.is_some() { "model3d" } else { "slide" })
                    || site.ambiguous
                    || !matched.insert(site.frame.id)
                {
                    return Err(refused("zoom"));
                }
                if let Some(c) = changes.first() {
                    let start = edits.len();
                    let jump = c.target.and_then(|i| jumps.get(&i));
                    let refresh =
                        !site.cover && jump.is_some_and(|j| Some(j.id) != site.frame.target);
                    if refresh && image.is_empty() {
                        image = preview(
                            &mut candidate,
                            owner,
                            super::conformance_image_relationship(conformance),
                        )?;
                    }
                    let model = models.and_then(|ms| ms.first());
                    let [asset, picture] = if let Some(m) = model {
                        model3d::replace(&mut candidate, owner, m, &site, image_rel)?
                    } else {
                        [None, None]
                    };
                    let fit = asset
                        .as_deref()
                        .map(|id| model3d::fit(&mut self.model_fits, &candidate, owner, id))
                        .transpose()?;
                    patch(
                        before,
                        &site,
                        c,
                        jump,
                        picture.as_deref().or(refresh.then_some(image.as_str())),
                        model.map(|m| (m, asset.as_deref().zip(fit))),
                        &mut edits,
                    )?;
                    for (_, replacement) in &edits[start..] {
                        growth = growth.saturating_add(replacement.len());
                    }
                    if growth > limits.output_bytes() {
                        return Err(Error::Limit {
                            kind: crate::opened::LimitKind::Codec(
                                crate::opened::CodecLimitKind::OutputBytes,
                            ),
                            observed: growth,
                            maximum: limits.output_bytes(),
                        });
                    }
                } else {
                    edits.push((site.block, Vec::new()));
                }
                Ok(())
            })?;
            if matched != *ids {
                return Err(refused("zoom"));
            }
            let next = super::action_extras::splice(before, edits)?;
            if changes.is_empty()
                && let Err(error) = xml::validate_shape_removal_dependencies(&next, ids)
            {
                if error.refusal().is_some() {
                    let references = xml::shape_reference_ids(&next)?;
                    frame::scan(before, &mut |site| {
                        if ids.contains(&site.frame.id) && references.contains(&site.frame.id) {
                            return Err(Error::ReferencedZoom {
                                slide: slide + 1,
                                name: site.frame.name,
                            });
                        }
                        Ok(())
                    })?;
                }
                return Err(error);
            }
            next
        } else {
            xml::append_shape_with_limit(
                candidate.get_part(owner)?.blob(),
                fragments.as_bytes(),
                limits.output_bytes(),
            )?
        };
        if next.len() > limits.output_bytes() {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::OutputBytes),
                observed: next.len(),
                maximum: limits.output_bytes(),
            });
        }
        let staged = crate::shape::Scene::read(&next, limits)?;
        let mut selected = staged.iter().filter_map(crate::shape::Shape::id);
        if ids.is_empty() {
            if !selected
                .filter(|&n| n >= first)
                .map(|n| n - first)
                .eq(0..changes.len() as u32)
            {
                return Err(refused("zoom"));
            }
        } else if selected.by_ref().filter(|n| ids.contains(n)).count()
            != if changes.is_empty() { 0 } else { ids.len() }
        {
            return Err(refused("zoom"));
        }
        let part = candidate.get_part_mut(owner)?;
        let mut roots = Vec::new();
        if !ids.is_empty()
            && source != next
            && (changes.is_empty() || !jumps.is_empty() || models.is_some())
        {
            let before = super::shape_relationship_ids(source, part.rels())?;
            let after = super::shape_relationship_ids(&next, part.rels())?;
            for old in before.difference(&after) {
                // Drop the unused relationship for either kind. Only preview
                // images are owned by the zoom, never the destination slide.
                let Some(rel) = part.rels_mut().remove(old) else {
                    continue;
                };
                if !rel.is_external()
                    && (matches!(rel.reltype(), rt::IMAGE | rt::STRICT_IMAGE)
                        || (models.is_some()
                            && rel.reltype() == crate::model3d::MODEL_RELATIONSHIP))
                {
                    roots.push(rel.target_partname()?);
                }
            }
        }
        if models.is_some() && source == next {
            return Ok(());
        }
        part.set_blob(next);
        super::remove_unreferenced_dependencies(&mut candidate, roots)?;
        self.working = candidate;
        let owner = owner.clone();
        self.note_scene_read(&owner);
        if let Some(read) = self.scene_read.get_mut(&owner) {
            read.preserve_xml = true;
        }
        Ok(())
    }
}
