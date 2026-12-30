//! Replace the native image and its preview together. Only the host knows
//! which edited parts to record for undo.

use litchi_ooxml_common::picture::{Blip, SVG, TRANSPARENT_PNG};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::{BlobPart, OpcPackage, PackURI, Part, constants::relationship_type as rt};
use quick_xml::{NsReader, events::Event};

use super::{BLIP, ElementKind, Error, Limits, Result, STRICT_REL, Selection, locate};

fn ambiguous() -> Error {
    Error::ProtectedPaint(
        "src",
        "cannot identify the embedded picture sources, replace the picture instead",
    )
}

/// Stage the transparent raster for a new vector picture. The workbook
/// reserves its part name and records the change in its own undo history.
///
/// # Errors
/// Returns an error when the drawing part is missing.
pub fn add_preview(
    package: &mut OpcPackage,
    drawing: &PackURI,
    name: &PackURI,
    strict: bool,
) -> Result<String> {
    let id = package.get_part_mut(drawing)?.relate_to(
        &name.relative_ref(drawing.base_uri()),
        if strict { rt::STRICT_IMAGE } else { rt::IMAGE },
    );
    package.add_part(Box::new(BlobPart::new(
        name.clone(),
        "image/png".into(),
        TRANSPARENT_PNG.to_vec(),
    )));
    Ok(id)
}

/// Replace the image of a worksheet picture at its current ordinal. Return
/// every touched part, or an empty list for a byte-identical assignment.
pub fn replace_source(
    package: &mut OpcPackage,
    drawing: &PackURI,
    index: usize,
    expected: &PackURI,
    media: BlobPart,
    preview: Option<PackURI>,
) -> Result<Vec<PackURI>> {
    replace(
        package,
        drawing,
        Selection::Ordinal(index),
        Some(expected),
        media,
        preview,
    )
}

/// Replace the image of a unique top-level picture by its non-visual ID.
///
/// # Errors
/// Refuses a missing or ambiguous identity or an unresolved source.
pub fn replace_source_by_id(
    package: &mut OpcPackage,
    drawing: &PackURI,
    id: u32,
    media: BlobPart,
    preview: Option<PackURI>,
) -> Result<Vec<PackURI>> {
    replace(
        package,
        drawing,
        Selection::DrawingId(id),
        None,
        media,
        preview,
    )
}

fn replace(
    package: &mut OpcPackage,
    drawing: &PackURI,
    selection: Selection,
    expected: Option<&PackURI>,
    media: BlobPart,
    preview: Option<PackURI>,
) -> Result<Vec<PackURI>> {
    let part = package.get_part(drawing)?;
    let limits = Limits::from_source_limits(package.read_limits());
    let xml = part.blob();
    let pic = locate(xml, ElementKind::Picture, selection, None, None, limits)
        .map_err(|_| ambiguous())?;
    let at = pic.slots[BLIP].as_ref().ok_or_else(ambiguous)?.start;
    let blip = Blip::read(xml, at).ok_or_else(ambiguous)?;
    let mut rels = part.rels().clone();
    let target = |id: &str| {
        let rel = rels
            .get(id)
            .filter(|r| !r.is_external() && matches!(r.reltype(), rt::IMAGE | rt::STRICT_IMAGE))
            .ok_or_else(ambiguous)?;
        Ok::<_, Error>(rel.target_partname()?)
    };
    let raster = target(blip.raster().ok_or_else(ambiguous)?)?;
    if expected.is_some_and(|name| !raster.is_equivalent_to(name)) {
        return Err(ambiguous());
    }
    let vector = blip.svg().map(target).transpose()?;
    let same = |name: &PackURI, bytes: &[u8], mime: &str| {
        package
            .get_part(name)
            .is_ok_and(|p| p.content_type() == mime && p.blob() == bytes)
    };
    if match (&vector, &preview) {
        (Some(old), Some(_)) => same(old, media.blob(), SVG),
        (None, None) => same(&raster, media.blob(), media.content_type()),
        _ => false,
    } {
        return Ok(Vec::new());
    }

    let strict = pic.rel == STRICT_REL;
    let mut add = |name: &PackURI| {
        rels.get_or_add(
            if strict { rt::STRICT_IMAGE } else { rt::IMAGE },
            &name.relative_ref(drawing.base_uri()),
        )
        .r_id()
        .to_owned()
    };
    let source = add(media.partname());
    let fallback = preview.as_ref().map(add);
    let next = blip.replace(
        xml,
        fallback.as_deref().unwrap_or(&source),
        fallback.as_ref().map(|_| source.as_str()),
        strict,
    );
    limits.drawing_bytes(next.len())?;
    // Keep a relationship referenced anywhere else, also by an unprojected
    // object, through another prefix or a character reference.
    let mut released = [blip.raster(), blip.svg()];
    visit_relationships(&next, &mut |_, value| {
        for id in &mut released {
            if *id == Some(value) {
                *id = None;
            }
        }
    })
    .map_err(|_| ambiguous())?;
    for id in released.into_iter().flatten() {
        rels.remove(id);
    }
    let mut touched = vec![drawing.clone(), media.partname().clone()];
    let owner = package.get_part_mut(drawing)?;
    owner.set_blob(next);
    *owner.rels_mut() = rels;
    package.add_part(Box::new(media));
    if let Some(name) = preview {
        touched.push(name.clone());
        package.add_part(Box::new(BlobPart::new(
            name,
            "image/png".to_owned(),
            TRANSPARENT_PNG.to_vec(),
        )));
    }
    for name in [Some(raster), vector].into_iter().flatten() {
        if !litchi_opc::patch::is_referenced(package, &name)
            && let Some(part) = package.part_metadata(&name)
            && part.content_type().starts_with("image/")
            && part.rels().is_empty()
        {
            let stored = part.partname().clone();
            if package.remove_part(&stored) {
                touched.push(stored);
            }
        }
    }
    Ok(touched)
}

/// Visit each relationship reference with the byte offset of its start tag.
/// Read the whole drawing so that inherited bindings and extensions count.
///
/// # Errors
/// Returns an error for malformed drawing markup or relationship values.
pub fn visit_relationships(xml: &[u8], visit: &mut dyn FnMut(usize, &str)) -> Result<()> {
    let mut reader = NsReader::from_reader(xml);
    let origin = litchi_core::xml::ReaderOrigin::of(xml);
    loop {
        let pos = reader.buffer_position();
        match reader.read_event().map_err(|_| super::ambiguous())? {
            Event::Start(tag) | Event::Empty(tag) => {
                for attr in tag.checked_attributes() {
                    let attr = attr.map_err(|_| super::ambiguous())?;
                    if attr.key.prefix().is_some()
                        && super::is_relationship(reader.resolver().resolve_attribute(attr.key).0)?
                    {
                        let value = litchi_drawingml::lexical::string(&attr, tag.decoder())?;
                        visit(origin.offset(pos).ok_or_else(super::ambiguous)?, &value);
                    }
                }
            },
            Event::Eof => return Ok(()),
            _ => {},
        }
    }
}
