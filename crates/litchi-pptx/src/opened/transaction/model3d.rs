//! 3D graphic frames share the zoom writer's slide splice and fallback transforms.
use super::{Edit, Working, invalid, links::escape_attribute, ole::picture_xml};
use crate::model3d::{
    Change, Fit, GRAPHIC_URI, MODEL_CONTENT_TYPE, MODEL_RELATIONSHIP, Source, is_model_content_type,
};
use crate::shape::zoom::{Change as Geometry, frame::Site};
use crate::{Error, Result};
use litchi_opc::{BlobPart, PackURI};
use std::collections::BTreeSet;

pub(super) fn refused(key: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedProperty,
        key,
        "the model needs an unambiguous embedded frame and picture fallback; restore them in PowerPoint",
    )
}

impl Edit {
    /// Append 3D models, or set the selected frames by shape ID. With selected
    /// IDs and no changes, remove the frames and retire unused assets.
    ///
    /// # Errors
    /// Returns an error for missing media, incompatible frames, invalid geometry
    /// or removal that would leave dangling shape references.
    pub fn edit_model_frames(
        &mut self,
        slide: usize,
        ids: &BTreeSet<u32>,
        changes: &[Change],
    ) -> Result<()> {
        if !ids.is_empty() && changes.len() > 1 {
            return Err(invalid("expected one model change for the selected shapes"));
        }
        let frames: Vec<_> = changes
            .iter()
            .map(|c| Geometry {
                bounds: c.bounds,
                name: c.name.clone(),
                ..Geometry::default()
            })
            .collect();
        self.write_frames(slide, ids, &frames, Some(changes))
    }
}

// Replaying a CID must not parse the mesh JSON for every instance. A weak
// reference also invalidates the entry when the part changes its payload.
pub(super) type Fits = std::collections::HashMap<PackURI, (std::sync::Weak<Vec<u8>>, Fit)>;

pub(super) fn fit(
    cache: &mut Option<Box<Fits>>,
    package: &Working,
    owner: &PackURI,
    id: &str,
) -> Result<Fit> {
    use std::sync::Arc;
    let name = package
        .get_part(owner)?
        .rels()
        .get(id)
        .ok_or_else(|| invalid("missing GLB relationship"))?
        .target_partname()?;
    let bytes = package.get_part(&name)?.blob_arc();
    let cache = cache.get_or_insert_with(Box::default);
    let payload = Arc::downgrade(&bytes);
    if let Some((old, fit)) = cache.get(&name)
        && old.ptr_eq(&payload)
    {
        return Ok(*fit);
    }
    let fit = Fit::read(&bytes)?;
    cache.insert(name, (payload, fit));
    Ok(fit)
}

pub(super) fn attach(
    package: &mut Working,
    owner: &PackURI,
    source: &Source,
    kind: &str,
    old: Option<&str>,
) -> Result<String> {
    let model = kind == MODEL_RELATIONSHIP;
    let valid = |mime: &str| {
        if model {
            is_model_content_type(mime)
        } else {
            mime.starts_with("image/")
        }
    };
    let name = match source {
        Source::Part(name) => {
            let bad_reference = || Error::ModelInput {
                property: if model { "src" } else { "preview" },
                reason: "the media reference must name an existing resource of the correct type"
                    .into(),
            };
            if package.part_metadata(name).is_none() {
                return Err(bad_reference());
            }
            let part = package.get_part(name)?;
            if !valid(part.content_type()) {
                return Err(bad_reference());
            }
            name.clone()
        },
        Source::Embed(data) => {
            if let Some(old) = old
                && let Some(rel) = package.get_part(owner)?.rels().get(old)
                && !rel.is_external()
                && rel.reltype() == kind
            {
                let part = package.get_part(&rel.target_partname()?)?;
                if valid(part.content_type()) && part.blob() == data.data.as_slice() {
                    return Ok(old.to_owned());
                }
            }
            if !valid(&data.content_type) || data.data.is_empty() {
                return Err(invalid("invalid model resource"));
            }
            let name = PackURI::new(&data.part_name)?;
            if package.part_metadata(&name).is_none() {
                package.try_add_part(Box::new(BlobPart::new_shared(
                    name.clone(),
                    if model {
                        MODEL_CONTENT_TYPE.into()
                    } else {
                        data.content_type.clone()
                    },
                    data.data.clone().into_shared(),
                )))?;
            } else {
                let part = package.get_part(&name)?;
                if !valid(part.content_type()) || part.blob() != data.data.as_slice() {
                    return Err(invalid(
                        "model resource name conflicts with an existing part",
                    ));
                }
            }
            name
        },
    };
    Ok(package
        .get_part_mut(owner)?
        .relate_to(&name.relative_ref(owner.base_uri()), kind))
}

pub(super) fn replace(
    package: &mut Working,
    owner: &PackURI,
    change: &Change,
    site: &Site,
    image_rel: &str,
) -> Result<[Option<String>; 2]> {
    let model = site.model.as_ref().ok_or_else(|| refused("model3d"))?;
    let mut ids = [None, None];
    if let Some(src) = &change.src {
        if site.model_key.is_empty() {
            return Err(refused("src"));
        }
        ids[0] = Some(attach(
            package,
            owner,
            src,
            MODEL_RELATIONSHIP,
            model.asset.as_deref(),
        )?);
    }
    if let Some(src) = &change.preview {
        // Keep independent raster and fallback IDs if both already show
        // the supplied picture.
        if model.preview != model.fallback
            && let Source::Embed(image) = src
        {
            let same = |id: Option<&str>| -> Result<bool> {
                let Some(rel) = id.and_then(|id| package.get_part(owner).ok()?.rels().get(id))
                else {
                    return Ok(false);
                };
                Ok(!rel.is_external()
                    && rel.reltype() == image_rel
                    && package.get_part(&rel.target_partname()?)?.blob() == image.data.as_slice())
            };
            if same(model.preview.as_deref())? && same(model.fallback.as_deref())? {
                return Ok(ids);
            }
        }
        ids[1] = Some(attach(
            package,
            owner,
            src,
            image_rel,
            model.preview.as_deref(),
        )?);
    }
    Ok(ids)
}

pub(super) fn render(
    c: &Change,
    fit: Fit,
    id: u32,
    asset: &str,
    image: &str,
    ns: (&str, &str, &str),
) -> String {
    let (p, a, r) = ns;
    let [x, y, w, h] = c.bounds.map(Option::unwrap_or_default);
    let name = c.name.as_deref().unwrap_or("3D Model");
    let image = escape_attribute(image);
    let description = c
        .alt
        .as_ref()
        .and_then(|v| v.as_deref())
        .map(|alt| format!(r#" descr="{}""#, escape_attribute(alt)))
        .unwrap_or_default();
    let fallback = picture_xml((x, y, w, h), name, &image, id, None, &description);
    let asset = escape_attribute(asset);
    let name = escape_attribute(name);
    let [ax, ay, az] = c.rotation.map(Option::unwrap_or_default);
    let Fit {
        numerator,
        denominator,
        offset: [dx, dy, dz],
        distance,
    } = fit;
    let viewport = w.min(h);
    format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p="{p}" xmlns:a="{a}" xmlns:r="{r}"><mc:Choice xmlns:m="{GRAPHIC_URI}" Requires="m"><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{id}" name="{name}"{description}/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></p:xfrm><a:graphic><a:graphicData uri="{GRAPHIC_URI}"><m:model3d r:embed="{asset}"><m:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></m:spPr><m:camera><m:pos x="0" y="0" z="{distance}"/><m:up dx="0" dy="36000000" dz="0"/><m:lookAt x="0" y="0" z="0"/><m:perspective fov="2700000"/></m:camera><m:trans><m:meterPerModelUnit n="{numerator}" d="{denominator}"/><m:preTrans dx="{dx}" dy="{dy}" dz="{dz}"/><m:scale><m:sx n="1" d="1"/><m:sy n="1" d="1"/><m:sz n="1" d="1"/></m:scale><m:rot ax="{ax}" ay="{ay}" az="{az}"/><m:postTrans dx="0" dy="0" dz="0"/></m:trans><m:raster rName="Office3DRenderer" rVer="16.0.8326"><m:blip r:embed="{image}"/></m:raster><m:objViewport viewportSz="{viewport}"/><m:ambientLight><m:clr><a:scrgbClr r="100000" g="100000" b="100000"/></m:clr><m:illuminance n="1" d="1"/></m:ambientLight></m:model3d></a:graphicData></a:graphic></p:graphicFrame></mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#
    )
}
