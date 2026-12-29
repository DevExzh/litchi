//! Worksheet attachment inventory. Only metadata is read for the payload and preview.
use super::{markup, rt, vml};
use crate::error::Result;
use crate::ole_objects::{
    OleObject, OleObjectAnchor, OleObjectRelationshipKind, parse_ole_objects,
};
use litchi_opc::{PackURI, Relationships};
use litchi_spreadsheet_drawing::chart::replay::Package;
use std::collections::HashMap;

/// A part referenced by an embedded object.
#[derive(Clone, Debug)]
pub struct Part {
    /// Absolute package part name.
    pub name: PackURI,
    /// Media type from the package.
    pub content_type: String,
    /// Uncompressed length in bytes.
    pub size: u64,
}

/// An object in worksheet order. Unresolved or external references have no part.
#[derive(Clone, Debug)]
pub struct Attachment {
    /// Worksheet metadata, without payload bytes.
    pub object: OleObject,
    /// The stored object or package.
    pub content: Option<Part>,
    /// The image shown on the worksheet.
    pub preview: Option<Part>,
    /// The two markers, from the VML picture for older workbooks.
    pub anchor: Option<OleObjectAnchor>,
}

pub(crate) fn present(rels: &Relationships) -> bool {
    rels.iter().any(|r| {
        matches!(
            r.reltype(),
            rt::OLE_OBJECT | rt::STRICT_OLE_OBJECT | rt::PACKAGE | rt::STRICT_PACKAGE
        )
    })
}

pub(super) fn part(
    pkg: Package<'_>,
    rels: &Relationships,
    id: &str,
    image: bool,
) -> Result<Option<Part>> {
    use litchi_ooxml_common::embedded;
    let name = if image {
        rels.get(id)
            .filter(|r| !r.is_external() && matches!(r.reltype(), rt::IMAGE | rt::STRICT_IMAGE))
            .and_then(|r| r.target_partname().ok())
    } else {
        embedded::target(rels, id)
    };
    let Some(name) = name else { return Ok(None) };
    if !name.as_str().starts_with(if image {
        "/xl/media/"
    } else {
        "/xl/embeddings/"
    }) {
        return Ok(None);
    }
    let info = match pkg {
        Package::Eager(p) => embedded::part_info(p, &name)?,
        Package::Source(p) => embedded::source_part_info(p, &name)?,
    };
    Ok(info
        .filter(|(ty, _)| {
            if image {
                crate::ole_objects::model::is_image_content_type(ty)
            } else {
                embedded::ObjectContent::accepts_content_type(ty) && !ty.starts_with("image/")
            }
        })
        .map(|(content_type, size)| Part {
            name,
            content_type,
            size,
        }))
}

pub(crate) fn list(pkg: Package<'_>, rels: &Relationships, xml: &[u8]) -> Result<Vec<Attachment>> {
    let objects = parse_ole_objects(xml)?.unwrap_or_default().objects;
    let mut legacy = HashMap::new();
    if objects.iter().any(|o| o.properties.is_none()) {
        let layout = crate::part_edit::WorksheetLayout::scan(xml)?;
        if let Some(r) = layout
            .child("legacyDrawing")
            .and_then(|c| rels.get(c.relationship_id.as_deref()?))
            && !r.is_external()
            && matches!(r.reltype(), rt::VML_DRAWING)
        {
            let uri = r.target_partname()?;
            let data;
            let (bytes, links, limits) = match pkg {
                Package::Eager(p) => {
                    let item = p.get_part(&uri)?;
                    (item.blob(), item.rels(), p.read_limits())
                },
                Package::Source(p) => {
                    let item = p.part(&uri)?;
                    data = item.data()?;
                    (data.as_bytes(), item.rels(), p.read_limits())
                },
            };
            for shape in vml::shapes(bytes, &vml::Limits::from_source_limits(limits))? {
                let fragment = &bytes[shape.span];
                if let Some(id) = markup::vml_shape_id(fragment) {
                    let preview = markup::vml_image_relationship(fragment)
                        .map(|(_, rid)| part(pkg, links, &rid, true))
                        .transpose()?
                        .flatten();
                    legacy.insert(id, (super::vml_anchor(fragment), preview));
                }
            }
        }
    }
    objects
        .into_iter()
        .map(|mut object| {
            let content = part(pkg, rels, &object.relationship_id, false)?;
            if rels
                .get(&object.relationship_id)
                .is_some_and(|r| matches!(r.reltype(), rt::PACKAGE | rt::STRICT_PACKAGE))
            {
                object.relationship_kind = OleObjectRelationshipKind::Package;
            }
            let (anchor, preview) = match &object.properties {
                Some(p) => (
                    Some(p.anchor.clone()),
                    part(pkg, rels, &p.preview_relationship_id, true)?,
                ),
                None => legacy.remove(&object.shape_id).unwrap_or_default(),
            };
            Ok(Attachment {
                object,
                content,
                anchor,
                preview,
            })
        })
        .collect()
}
