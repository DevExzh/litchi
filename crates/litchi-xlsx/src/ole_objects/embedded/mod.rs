//! Shared worksheet, VML and DrawingML edits for embedded objects.

use litchi_core::edit::RefusalKind;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{BlobPart, OpcPackage, PackURI};
use litchi_spreadsheet_drawing::{objects, vml};
use std::collections::HashSet;
use std::ops::Range;

#[cfg(feature = "equation")]
use crate::equation_objects::list;
use crate::error::{Error, Result, invalid};
use crate::ole_objects::{OleObject, OleObjectMarker, codec::scan};
use crate::part_edit::WorksheetLayout;
use markup::{Collection, EMU_PER_PIXEL, MAX_OBJECTS, PICTURE_SHAPE_TYPE};
pub use read::{Attachment, Part};
pub(crate) use read::{list as attachments, present};
pub use write::{Change, bounds, valid_program};

pub(crate) mod markup;
mod read;
mod write;

/// The largest shape id Office supports for an OLE object.
const MAX_SHAPE_ID: u32 = 67_098_623;

pub(crate) fn refused(kind: RefusalKind, operation: &'static str, reason: &'static str) -> Error {
    Error::refused(kind, operation, reason)
}

// ---------------------------------------------------------------------------
// Graph helpers

/// The first free part name `{prefix}{N}{suffix}`.
fn free_name(opc: &OpcPackage, prefix: &str, suffix: &str) -> Result<PackURI> {
    for index in 1_u32..=1_000_000 {
        let candidate = PackURI::new(format!("{prefix}{index}{suffix}"))
            .map_err(|error| invalid(error.to_string()))?;
        // A missing target can still belong to an existing object or preview.
        if opc.part_metadata(&candidate).is_none() && !opc.inbound(&candidate).any() {
            return Ok(candidate);
        }
    }
    Err(invalid("no free part name is left"))
}

/// Remove each part of `parts` no relationship targets any more.
fn drop_orphans(opc: &mut OpcPackage, parts: impl IntoIterator<Item = PackURI>) {
    for part in parts {
        if !opc.inbound(&part).any() {
            opc.remove_part(&part);
        }
    }
}

/// The internal target of relationship `id` of `owner`.
fn target(opc: &OpcPackage, owner: &PackURI, id: &str) -> Result<Option<PackURI>> {
    let Some(relationship) = opc.get_part(owner)?.rels().get(id) else {
        return Ok(None);
    };
    if relationship.is_external() {
        return Ok(None);
    }
    Ok(Some(relationship.target_partname()?))
}

/// The worksheet's VML drawing: its relationship id and part name.
fn legacy_drawing(
    opc: &OpcPackage,
    worksheet: &PackURI,
    layout: &WorksheetLayout,
) -> Result<Option<(String, PackURI)>> {
    let Some(child) = layout.child("legacyDrawing") else {
        return Ok(None);
    };
    let id = child
        .relationship_id
        .clone()
        .ok_or_else(|| invalid("legacyDrawing has no relationship id"))?;
    let part = target(opc, worksheet, &id)?
        .ok_or_else(|| invalid("the legacyDrawing relationship is missing or external"))?;
    Ok(Some((id, part)))
}

fn vml_limits(opc: &OpcPackage) -> vml::Limits {
    vml::Limits::from_source_limits(opc.read_limits())
}

fn drawing_limits(opc: &OpcPackage) -> objects::Limits {
    objects::Limits::from_source_limits(opc.read_limits())
}

/// The span and shape id of each shape of a VML drawing.
fn vml_shapes(opc: &OpcPackage, xml: &[u8]) -> Result<Vec<(Range<usize>, Option<u32>)>> {
    Ok(vml::shapes(xml, &vml_limits(opc))?
        .into_iter()
        .map(|shape| {
            let id = markup::vml_shape_id(&xml[shape.span.clone()]);
            (shape.span, id)
        })
        .collect())
}

/// The worksheet's `<oleObjects>` entries.
fn collection(xml: &[u8], layout: &WorksheetLayout) -> Result<Option<Collection>> {
    layout
        .child("oleObjects")
        .map(|child| Collection::scan(xml, child.span.clone()))
        .transpose()
}

/// The parsed object `shape_id` and its siblings.
fn parsed(
    xml: &[u8],
    layout: &WorksheetLayout,
    shape_id: u32,
) -> Result<(OleObject, Vec<OleObject>)> {
    let objects = scan::objects(xml, Some(layout))?
        .ok_or_else(|| invalid("the worksheet has no oleObjects"))?
        .objects;
    let (mine, others): (Vec<_>, Vec<_>) = objects
        .into_iter()
        .partition(|object| object.shape_id == shape_id);
    let object = mine
        .into_iter()
        .next()
        .ok_or_else(|| invalid("the embedded object vanished from oleObjects"))?;
    Ok((object, others))
}

// ---------------------------------------------------------------------------
// Add

pub(crate) fn add_object(
    opc: &mut OpcPackage,
    worksheet: &PackURI,
    sheet: usize,
    frame: markup::Frame,
    prog_id: &str,
    object: &litchi_ooxml_common::embedded::ObjectContent,
    (image_bytes, mime, ext): (Vec<u8>, &str, &str),
) -> Result<(u32, usize)> {
    let mut xml = opc.get_part(worksheet)?.blob().to_vec();
    let layout = WorksheetLayout::scan(&xml)?;
    if layout.strict {
        return Err(refused(
            RefusalKind::UnsupportedContent,
            "add_attachment",
            "embedded objects are written to Transitional worksheets only",
        ));
    }
    let existing = scan::objects(&xml, Some(&layout))?
        .map(|objects| objects.objects)
        .unwrap_or_default();
    if existing.len() >= MAX_OBJECTS {
        return Err(refused(
            RefusalKind::InvalidValue,
            "add_attachment",
            "the worksheet holds the most OLE objects it may",
        ));
    }
    let vml = legacy_drawing(opc, worksheet, &layout)?;
    let drawing = objects::drawing_of(opc.get_part(worksheet)?.rels())?;

    // A shape id no VML drawing of the workbook, worksheet object or drawing
    // shape uses (`vml_ids`): in the VML drawing's own block when the sheet
    // has one, else in a new block past every block a VML drawing claims.
    let mut taken: HashSet<u32> = existing.iter().map(|object| object.shape_id).collect();
    if let Some(name) = &drawing {
        taken.extend(markup::scan_drawing(opc.get_part(name)?.blob(), None)?.ids);
    }
    let allocation =
        crate::vml_ids::allocate(opc, vml.as_ref().map(|(_, name)| name), sheet, &taken)?;
    let (next, block) = (allocation.id, allocation.block);
    if next > MAX_SHAPE_ID {
        return Err(refused(
            RefusalKind::InvalidValue,
            "add_attachment",
            "no shape id is left for a new object",
        ));
    }
    let shape_id = next;

    let embedding = write::store(opc, object)?;
    let image = free_name(opc, "/xl/media/image", &format!(".{ext}"))?;
    opc.add_part(Box::new(BlobPart::new(
        image.clone(),
        mime.to_owned(),
        image_bytes,
    )));
    let base = worksheet.base_uri();
    let part = opc.get_part_mut(worksheet)?;
    let object_id = part.relate_to(&embedding.relative_ref(base), write::relationship(object));
    let preview_id = part.relate_to(&image.relative_ref(base), rt::IMAGE);

    // The VML picture shape.
    match vml {
        Some((_, name)) => {
            let relationship = opc
                .get_part_mut(&name)?
                .relate_to(&image.relative_ref(name.base_uri()), rt::IMAGE);
            let vml_xml = opc.get_part(&name)?.blob();
            let z = vml::shapes(vml_xml, &vml_limits(opc))?.len() + 1;
            let close = vml::rfind(vml_xml, b"</xml>")
                .ok_or_else(|| invalid("the VML drawing has no closing xml element"))?;
            let mut fragment = String::new();
            if !vml::contains(vml_xml, b"\"_x0000_t75\"")
                && !vml::contains(vml_xml, b"'_x0000_t75'")
            {
                fragment.push_str(PICTURE_SHAPE_TYPE);
            }
            fragment.push_str(&markup::vml_shape(shape_id, &relationship, &frame, z));
            let mut out = vml_xml.to_vec();
            out.splice(close..close, fragment.into_bytes());
            opc.get_part_mut(&name)?.set_blob(out);
        },
        None => {
            let name = free_name(opc, "/xl/drawings/vmlDrawing", ".vml")?;
            opc.add_part(Box::new(BlobPart::new(
                name.clone(),
                ct::OFC_VML_DRAWING.to_owned(),
                Vec::new(),
            )));
            let relationship = opc
                .get_part_mut(&name)?
                .relate_to(&image.relative_ref(name.base_uri()), rt::IMAGE);
            let shape = markup::vml_shape(shape_id, &relationship, &frame, 1);
            opc.get_part_mut(&name)?
                .set_blob(markup::new_vml_drawing(block, &shape).into_bytes());
            let id = opc
                .get_part_mut(worksheet)?
                .relate_to(&name.relative_ref(base), rt::VML_DRAWING);
            let layout = WorksheetLayout::scan(&xml)?;
            xml = layout.insert_relationship_child(&xml, "legacyDrawing", &id)?;
        },
    }

    // The hidden drawing shape.
    let fragment = markup::drawing_anchor(shape_id, &frame.anchor);
    let limits = drawing_limits(opc);
    match drawing {
        Some(name) => {
            let out = objects::append(opc.get_part(&name)?.blob(), &fragment, &limits)?;
            opc.get_part_mut(&name)?.set_blob(out);
        },
        None => {
            let name = free_name(opc, "/xl/drawings/drawing", ".xml")?;
            let out = objects::append(objects::EMPTY_DRAWING.as_bytes(), &fragment, &limits)?;
            opc.add_part(Box::new(BlobPart::new(
                name.clone(),
                ct::OFC_DRAWING.to_owned(),
                out,
            )));
            let id = opc
                .get_part_mut(worksheet)?
                .relate_to(&name.relative_ref(base), rt::DRAWING);
            let layout = WorksheetLayout::scan(&xml)?;
            xml = layout.insert_relationship_child(&xml, "drawing", &id)?;
        },
    }

    // The worksheet entry.
    let layout = WorksheetLayout::scan(&xml)?;
    let entry = markup::worksheet_entry(
        &layout.prefix,
        prog_id,
        shape_id,
        &object_id,
        &preview_id,
        &frame.anchor,
    );
    xml = match collection(&xml, &layout)? {
        Some(Collection {
            close: Some(close), ..
        }) => markup::splice(&xml, vec![(close..close, entry)]),
        Some(Collection { span, .. }) => markup::splice(
            &xml,
            vec![(span, markup::worksheet_collection(&layout.prefix, &entry))],
        ),
        None => {
            let at = markup::collection_position(
                layout
                    .children
                    .iter()
                    .map(|child| (child.name.as_slice(), child.span.start)),
                layout.root_close,
            );
            markup::splice(
                &xml,
                vec![(at..at, markup::worksheet_collection(&layout.prefix, &entry))],
            )
        },
    };
    opc.get_part_mut(worksheet)?.set_blob(xml);
    Ok((shape_id, existing.len()))
}

/// Refuse a staged graph whose worksheet does not list `shape_id` as an
/// equation object with a readable embedding.
#[cfg(feature = "equation")]
pub(crate) fn read_back(opc: &OpcPackage, worksheet: &PackURI, shape_id: u32) -> Result<()> {
    let objects = list(opc, worksheet)?;
    match objects.iter().find(|object| object.shape_id() == shape_id) {
        Some(object) if object.native().is_some() => Ok(()),
        _ => Err(Error::Internal(
            "the written equation object did not read back",
        )),
    }
}

// ---------------------------------------------------------------------------
// Set

/// Where an object's preview is referenced: the worksheet relationship of
/// its `objectPr` and the VML relationship of its shape's `v:imagedata`.
#[cfg(feature = "equation")]
struct PreviewUse {
    worksheet_id: Option<String>,
    vml: Option<(PackURI, Range<usize>, String)>,
}

#[cfg(feature = "equation")]
pub(crate) fn set_object(
    opc: &mut OpcPackage,
    worksheet: &PackURI,
    shape_id: u32,
    embedding: &PackURI,
    object: Vec<u8>,
    png: Vec<u8>,
    size: (f64, f64),
) -> Result<()> {
    opc.get_part_mut(embedding)?.set_blob(object);
    let mut xml = opc.get_part(worksheet)?.blob().to_vec();
    let layout = WorksheetLayout::scan(&xml)?;
    let (current, others) = parsed(&xml, &layout, shape_id)?;
    // A VML drawing or drawing whose part is missing is left alone.
    let vml =
        legacy_drawing(opc, worksheet, &layout)?.filter(|(_, name)| opc.get_part(name).is_ok());
    let spid = format!("_x0000_s{shape_id}");

    // The VML shape, its image relationship and the other shapes' ones.
    let mut vml_shape: Option<(PackURI, Range<usize>)> = None;
    let mut other_vml_ids = HashSet::new();
    if let Some((_, name)) = &vml {
        let vml_xml = opc.get_part(name)?.blob();
        for (span, id) in vml_shapes(opc, vml_xml)? {
            if id == Some(shape_id) && vml_shape.is_none() {
                vml_shape = Some((name.clone(), span));
            } else if let Some((_, relid)) = markup::vml_image_relationship(&vml_xml[span]) {
                other_vml_ids.insert(relid);
            }
        }
    }
    let uses = PreviewUse {
        worksheet_id: current
            .properties
            .as_ref()
            .map(|properties| properties.preview_relationship_id.clone()),
        vml: match &vml_shape {
            Some((name, span)) => {
                let shape = &opc.get_part(name)?.blob()[span.clone()];
                markup::vml_image_relationship(shape)
                    .map(|(at, id)| (name.clone(), span.start + at.start..span.start + at.end, id))
            },
            None => None,
        },
    };
    let shared_worksheet_id = uses.worksheet_id.as_ref().is_some_and(|id| {
        others.iter().any(|other| {
            other
                .properties
                .as_ref()
                .is_some_and(|properties| &properties.preview_relationship_id == id)
        })
    });
    let shared_vml_id = uses
        .vml
        .as_ref()
        .is_some_and(|(_, _, id)| other_vml_ids.contains(id));
    let worksheet_target = match &uses.worksheet_id {
        Some(id) => target(opc, worksheet, id)?,
        None => None,
    };
    let vml_target = match &uses.vml {
        Some((name, _, id)) => target(opc, name, id)?,
        None => None,
    };
    let mut targets: Vec<PackURI> = worksheet_target
        .iter()
        .chain(&vml_target)
        .cloned()
        .collect();
    targets.dedup();
    let in_place = match targets.as_slice() {
        [part] => {
            !shared_worksheet_id
                && !shared_vml_id
                && opc.get_part(part)?.content_type() == ct::PNG
                && only_users(
                    opc,
                    part,
                    worksheet,
                    uses.worksheet_id.as_deref(),
                    uses.vml.as_ref(),
                )
        },
        _ => false,
    };
    let mut vml_edits: Vec<(Range<usize>, String)> = Vec::new();
    let mut worksheet_preview: Option<(String, String)> = None;
    if uses.worksheet_id.is_none() && uses.vml.is_none() {
        // Nothing shows a preview of this object.
    } else if in_place {
        opc.get_part_mut(&targets[0])?.set_blob(png);
    } else {
        let image = free_name(opc, "/xl/media/image", ".png")?;
        opc.add_part(Box::new(BlobPart::new(
            image.clone(),
            ct::PNG.to_owned(),
            png,
        )));
        if let Some(old) = &uses.worksheet_id {
            let id = opc
                .get_part_mut(worksheet)?
                .relate_to(&image.relative_ref(worksheet.base_uri()), rt::IMAGE);
            if !shared_worksheet_id {
                opc.get_part_mut(worksheet)?.rels_mut().remove(old);
            }
            worksheet_preview = Some((old.clone(), id));
        }
        if let Some((name, span, old)) = &uses.vml {
            let id = opc
                .get_part_mut(name)?
                .relate_to(&image.relative_ref(name.base_uri()), rt::IMAGE);
            if !shared_vml_id {
                opc.get_part_mut(name)?.rels_mut().remove(old);
            }
            vml_edits.push((span.clone(), id));
        }
        drop_orphans(opc, targets);
    }

    // The new frame, from the object's top-left corner.
    let from = current
        .properties
        .as_ref()
        .map(|properties| properties.anchor.from)
        .or_else(|| {
            let (name, span) = vml_shape.as_ref()?;
            vml_marker(&opc.get_part(name).ok()?.blob()[span.clone()], 0)
        });
    let frame = match from {
        Some(from) => Some(markup::Grid::read(&xml, from.row)?.frame_from(from, size)),
        None => None,
    };

    // The worksheet entry: its preview relationship and its `to` marker.
    let entries =
        collection(&xml, &layout)?.ok_or_else(|| invalid("the worksheet has no oleObjects"))?;
    let entry = entries
        .entry(shape_id)
        .ok_or_else(|| invalid("the embedded object has no oleObjects entry"))?
        .span
        .clone();
    let fragment = &xml[entry.clone()];
    let mut edits = match &frame {
        Some(frame) => markup::marker_edits(fragment, b"to", &frame.anchor.to)?,
        None => Vec::new(),
    };
    if let Some((old, new)) = &worksheet_preview {
        edits.extend(object_preview_edits(fragment, old, new)?);
    }
    let fragment = markup::splice(fragment, edits);
    xml = markup::splice(
        &xml,
        vec![(
            entry,
            String::from_utf8(fragment).map_err(|_| invalid("oleObjects entry is not UTF-8"))?,
        )],
    );
    opc.get_part_mut(worksheet)?.set_blob(xml);

    // The VML shape: its image relationship and its size.
    if let Some((name, span)) = &vml_shape {
        let vml_xml = opc.get_part(name)?.blob().to_vec();
        let shape = markup::splice(&vml_xml[span.clone()], {
            vml_edits
                .iter()
                .map(|(at, id)| (at.start - span.start..at.end - span.start, id.clone()))
                .collect()
        });
        let shape = match &frame {
            Some(frame) => markup::resize_vml_shape(&shape, frame, false),
            None => shape,
        };
        let mut out = vml_xml;
        out.splice(span.clone(), shape);
        opc.get_part_mut(name)?.set_blob(out);
    }

    // The hidden drawing shape's `to` marker.
    if let Some(frame) = &frame
        && let Some(name) = objects::drawing_of(opc.get_part(worksheet)?.rels())?
        && opc.get_part(&name).is_ok()
    {
        let drawing_xml = opc.get_part(&name)?.blob();
        if let Some(span) = markup::scan_drawing(drawing_xml, Some(&spid))?.object {
            let edits = markup::marker_edits(&drawing_xml[span.clone()], b"to", &frame.anchor.to)?;
            let anchor = markup::splice(&drawing_xml[span.clone()], edits);
            let mut out = drawing_xml.to_vec();
            out.splice(span, anchor);
            opc.get_part_mut(&name)?.set_blob(out);
        }
    }
    read_back(opc, worksheet, shape_id)
}

/// Whether every relationship targeting `part` is the object's own
/// preview relationship of the worksheet or of its VML drawing.
#[cfg(feature = "equation")]
fn only_users(
    opc: &OpcPackage,
    part: &PackURI,
    worksheet: &PackURI,
    worksheet_id: Option<&str>,
    vml: Option<&(PackURI, Range<usize>, String)>,
) -> bool {
    opc.inbound(part)
        .matches(litchi_opc::BrokenTarget::Skip)
        .all(|edge| {
            let Ok((Some(owner), relationship)) = edge else {
                return false;
            };
            let id = relationship.r_id();
            (owner.is_equivalent_to(worksheet) && worksheet_id == Some(id))
                || vml.is_some_and(|(name, _, relid)| owner.is_equivalent_to(name) && relid == id)
        })
}

/// The edits that point the `objectPr` of a worksheet entry at the
/// relationship `new` instead of `old`.
#[cfg(feature = "equation")]
fn object_preview_edits(
    fragment: &[u8],
    old: &str,
    new: &str,
) -> Result<Vec<(Range<usize>, String)>> {
    let mut edits = Vec::new();
    let mut cursor = 0;
    while let Some(at) = markup::find(fragment, b"objectPr", cursor) {
        cursor = at + 8;
        let Some(tag_end) = markup::find(fragment, b">", at) else {
            break;
        };
        let tag = &fragment[at..tag_end];
        for quote in [b'"', b'\''] {
            let mut needle = b":id=".to_vec();
            needle.push(quote);
            needle.extend_from_slice(old.as_bytes());
            needle.push(quote);
            if let Some(found) = markup::find(tag, &needle, 0) {
                let start = at + found + 5;
                edits.push((start..start + old.len(), litchi_core::xml::escape_xml(new)));
            }
        }
    }
    if edits.is_empty() {
        return Err(invalid("the objectPr preview relationship was not found"));
    }
    Ok(edits)
}

/// Read a corner of a VML picture in column, pixel, row, pixel order.
fn vml_marker(shape: &[u8], start: usize) -> Option<OleObjectMarker> {
    let open = markup::find(shape, b"<x:Anchor>", 0)? + b"<x:Anchor>".len();
    let close = markup::find(shape, b"</x:Anchor>", open)?;
    let text = std::str::from_utf8(&shape[open..close]).ok()?;
    let mut values = text.split(',').skip(start);
    let mut next = || values.next()?.trim().parse::<i64>().ok();
    Some(OleObjectMarker {
        column: u32::try_from(next()?).ok()?,
        column_offset: next()?.checked_mul(EMU_PER_PIXEL)?,
        row: u32::try_from(next()?).ok()?,
        row_offset: next()?.checked_mul(EMU_PER_PIXEL)?,
    })
}

fn vml_anchor(shape: &[u8]) -> Option<super::OleObjectAnchor> {
    Some(super::OleObjectAnchor {
        from: vml_marker(shape, 0)?,
        to: vml_marker(shape, 4)?,
        move_with_cells: None,
        size_with_cells: None,
    })
}

// Remove

pub(crate) fn remove_object(
    opc: &mut OpcPackage,
    worksheet: &PackURI,
    shape_id: u32,
) -> Result<()> {
    let mut xml = opc.get_part(worksheet)?.blob().to_vec();
    let mut orphans = Vec::new();

    // The worksheet entry, or the whole `<oleObjects>` with the last one.
    let layout = WorksheetLayout::scan(&xml)?;
    let (current, others) = parsed(&xml, &layout, shape_id)?;
    let entries =
        collection(&xml, &layout)?.ok_or_else(|| invalid("the worksheet has no oleObjects"))?;
    let entry = entries
        .entry(shape_id)
        .ok_or_else(|| invalid("the embedded object has no oleObjects entry"))?;
    let span = if entries.entries.len() == 1 {
        entries.span.clone()
    } else {
        entry.span.clone()
    };
    xml.drain(span);

    // Its relationships, kept when another object shares one.
    let mut drop_relationship = |opc: &mut OpcPackage, id: &str| -> Result<()> {
        if let Some(part) = target(opc, worksheet, id)? {
            orphans.push(part);
        }
        opc.get_part_mut(worksheet)?.rels_mut().remove(id);
        Ok(())
    };
    drop_relationship(opc, &current.relationship_id)?;
    if let Some(properties) = &current.properties
        && !others.iter().any(|other| {
            other.properties.as_ref().is_some_and(|theirs| {
                theirs.preview_relationship_id == properties.preview_relationship_id
            })
        })
    {
        drop_relationship(opc, &properties.preview_relationship_id)?;
    }

    // The VML shape, or the VML drawing with its last shape.
    let layout = WorksheetLayout::scan(&xml)?;
    if let Some((id, name)) = legacy_drawing(opc, worksheet, &layout)?
        && opc.get_part(&name).is_ok()
    {
        let vml_xml = opc.get_part(&name)?.blob().to_vec();
        let shapes = vml_shapes(opc, &vml_xml)?;
        if let Some((span, _)) = shapes.iter().find(|(_, id)| *id == Some(shape_id)) {
            let relationship = markup::vml_image_relationship(&vml_xml[span.clone()]);
            if shapes.len() == 1 {
                xml = layout
                    .remove_child(&xml, "legacyDrawing")
                    .ok_or_else(|| invalid("legacyDrawing vanished"))?;
                opc.get_part_mut(worksheet)?.rels_mut().remove(&id);
                orphans.push(name.clone());
            } else {
                if let Some((_, relid)) = relationship {
                    let shared = shapes.iter().any(|(other, id)| {
                        *id != Some(shape_id)
                            && markup::vml_image_relationship(&vml_xml[other.clone()])
                                .is_some_and(|(_, theirs)| theirs == relid)
                    });
                    if !shared {
                        if let Some(part) = target(opc, &name, &relid)? {
                            orphans.push(part);
                        }
                        opc.get_part_mut(&name)?.rels_mut().remove(&relid);
                    }
                }
                let mut out = vml_xml.clone();
                out.drain(span.clone());
                opc.get_part_mut(&name)?.set_blob(out);
            }
        }
    }

    // The hidden drawing shape, or the drawing with its last anchor.
    if let Some(name) = objects::drawing_of(opc.get_part(worksheet)?.rels())?
        && opc.get_part(&name).is_ok()
    {
        let drawing_xml = opc.get_part(&name)?.blob().to_vec();
        let scan = markup::scan_drawing(&drawing_xml, Some(&format!("_x0000_s{shape_id}")))?;
        if let Some(span) = scan.object {
            if scan.children == 1 && opc.get_part(&name)?.rels().iter().next().is_none() {
                let layout = WorksheetLayout::scan(&xml)?;
                if let Some(child) = layout.child("drawing")
                    && let Some(id) = child.relationship_id.clone()
                {
                    xml = layout
                        .remove_child(&xml, "drawing")
                        .ok_or_else(|| invalid("drawing vanished"))?;
                    opc.get_part_mut(worksheet)?.rels_mut().remove(&id);
                    orphans.push(name.clone());
                }
            } else {
                let mut out = drawing_xml;
                out.drain(span);
                opc.get_part_mut(&name)?.set_blob(out);
            }
        }
    }

    opc.get_part_mut(worksheet)?.set_blob(xml);
    // A VML drawing or drawing that is dropped releases its own targets.
    let mut released = Vec::new();
    for part in &orphans {
        if !opc.inbound(part).any()
            && let Ok(owner) = opc.get_part(part)
        {
            released.extend(
                owner
                    .rels()
                    .iter()
                    .filter(|relationship| !relationship.is_external())
                    .filter_map(|relationship| relationship.target_partname().ok()),
            );
        }
    }
    drop_orphans(opc, orphans);
    drop_orphans(opc, released);
    Ok(())
}
