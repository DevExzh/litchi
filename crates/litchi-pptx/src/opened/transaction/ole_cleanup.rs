//! Release legacy VML previews and unused content types of OLE frames.
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::{OpcPackage, PackURI};
use quick_xml::Reader;
use quick_xml::events::Event;
use std::collections::BTreeSet;
use std::ops::Range;

use super::{invalid, shape_relationship_ids, splice::Splice};
use crate::{Error, Result};

pub(super) fn refused(operation: &'static str, reason: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        operation,
        reason,
    )
}

/// How many relationships of the package name `part` as their target.
pub(super) fn references(package: &OpcPackage, part: &PackURI) -> usize {
    package
        .inbound(part)
        .matches(litchi_opc::BrokenTarget::Skip)
        .count()
}

/// The element ranges of the VML shapes in `vml` whose `id` (or `o:spid`)
/// is one of `spids`, and how many shapes the drawing holds.
fn vml_shapes(vml: &[u8], spids: &[&str]) -> Result<(Vec<Range<usize>>, usize)> {
    let mut reader = Reader::from_reader(vml);
    reader.config_mut().check_end_names = true;
    let unreadable = |_error| {
        refused(
            "remove_ole_equation",
            "the legacy VML drawing of the equation cannot be read",
        )
    };
    let mut depth = 0usize;
    // The open matching shape: its start and depth.
    let mut open: Option<(usize, usize)> = None;
    let mut found = Vec::new();
    let mut shapes = 0usize;
    loop {
        let start = usize::try_from(reader.buffer_position()).map_err(|_e| invalid("VML size"))?;
        let event = reader.read_event().map_err(unreadable)?;
        let end = usize::try_from(reader.buffer_position()).map_err(|_e| invalid("VML size"))?;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let empty = matches!(event, Event::Empty(_));
                if element.local_name().as_ref() == b"shape" {
                    shapes += 1;
                    let matches = element.checked_attributes().flatten().any(|attribute| {
                        let key = attribute.key.as_ref();
                        (key == b"id" || attribute.key.local_name().as_ref() == b"spid")
                            && std::str::from_utf8(&attribute.value)
                                .is_ok_and(|value| spids.contains(&value.trim()))
                    });
                    if matches && open.is_none() {
                        if empty {
                            found.push(start..end);
                        } else {
                            open = Some((start, depth));
                        }
                    }
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("unbalanced VML"))?;
                if let Some((at, level)) = open
                    && level == depth
                {
                    found.push(at..end);
                    open = None;
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok((found, shapes))
}

/// Relationship IDs the attributes of `xml` name, among `ids`.
fn named_ids(xml: &[u8], ids: &BTreeSet<String>) -> Result<BTreeSet<String>> {
    let mut reader = Reader::from_reader(xml);
    let mut out = BTreeSet::new();
    loop {
        match reader
            .read_event()
            .map_err(|error| Error::Xml(error.to_string()))?
        {
            Event::Start(ref element) | Event::Empty(ref element) => {
                for attribute in element.checked_attributes().flatten() {
                    if let Ok(value) = std::str::from_utf8(&attribute.value)
                        && ids.contains(value.trim())
                    {
                        out.insert(value.trim().to_owned());
                    }
                }
            },
            Event::Eof => return Ok(out),
            _ => {},
        }
    }
}

/// Remove the legacy VML shapes `spids` from the VML drawings `slide`
/// relates in `candidate`. A drawing left without shapes leaves the slide
/// (unless the slide XML `next` still names it); otherwise only the shapes
/// and the relationships they alone used leave. Returns the parts to remove
/// when nothing else uses them.
pub(super) fn release_vml_shapes(
    candidate: &mut OpcPackage,
    slide: &PackURI,
    next: &[u8],
    spids: &[&str],
) -> Result<Vec<PackURI>> {
    let mut roots = Vec::new();
    if spids.is_empty() {
        return Ok(roots);
    }
    let drawings: Vec<(String, PackURI)> = candidate
        .get_part(slide)?
        .rels()
        .iter()
        .filter(|relationship| {
            !relationship.is_external() && relationship.reltype().ends_with("/vmlDrawing")
        })
        .map(|relationship| {
            Ok((
                relationship.r_id().to_owned(),
                relationship.target_partname()?,
            ))
        })
        .collect::<Result<_>>()?;
    let owner_rels = candidate.get_part(slide)?.rels().clone();
    let named = shape_relationship_ids(next, &owner_rels)?;
    for (id, part) in drawings {
        let vml = match candidate.get_part(&part) {
            Ok(vml) => vml.blob().to_vec(),
            Err(litchi_opc::OpcError::PartNotFound(_)) => continue,
            Err(error) => return Err(error.into()),
        };
        let (found, shapes) = vml_shapes(&vml, spids)?;
        if found.is_empty() {
            continue;
        }
        // A drawing another owner shares keeps its shapes.
        if references(candidate, &part) > 1 {
            continue;
        }
        if found.len() == shapes && !named.contains(&id) {
            if candidate
                .get_part_mut(slide)?
                .rels_mut()
                .remove(&id)
                .is_some()
            {
                roots.push(part);
            }
            continue;
        }
        let mut splice = Splice::default();
        for range in found {
            splice.replace(range, String::new());
        }
        let kept = splice.apply(&vml, usize::MAX)?;
        let drawing = candidate.get_part(&part)?;
        let ids: BTreeSet<String> = drawing
            .rels()
            .iter()
            .map(|relationship| relationship.r_id().to_owned())
            .collect();
        let before = named_ids(&vml, &ids)?;
        let after = named_ids(&kept, &ids)?;
        let drawing = candidate.get_part_mut(&part)?;
        drawing.set_blob(kept);
        for released in before.difference(&after) {
            if let Some(relationship) = drawing.rels_mut().remove(released)
                && !relationship.is_external()
            {
                roots.push(relationship.target_partname()?);
            }
        }
    }
    Ok(roots)
}

/// Drop from the content-types manifest of `candidate` the `Default`
/// entries for the extensions of parts `before` had and `candidate` no
/// longer has, when no remaining part uses the extension: a removed
/// object's `bin`, `wmf` and `vml` declarations leave with it.
pub(super) fn drop_unused_defaults(before: &OpcPackage, candidate: &mut OpcPackage) -> Result<()> {
    let remaining: BTreeSet<String> = candidate
        .iter_parts()
        .map(|part| part.partname().ext().to_ascii_lowercase())
        .collect();
    let dropped: BTreeSet<String> = before
        .iter_parts()
        .filter(|part| !candidate.contains_part(part.partname()))
        .map(|part| part.partname().ext().to_ascii_lowercase())
        .filter(|extension| !remaining.contains(extension) && extension != "rels")
        .collect();
    if dropped.is_empty() {
        return Ok(());
    }
    let limits = candidate.read_limits();
    let current = candidate.source_content_types(limits)?;
    let xml = current.bytes();
    let mut reader = Reader::from_reader(xml);
    let mut splice = Splice::default();
    let mut changed = false;
    loop {
        let start = usize::try_from(reader.buffer_position()).map_err(|_e| invalid("size"))?;
        let event = reader
            .read_event()
            .map_err(|error| Error::Xml(error.to_string()))?;
        let end = usize::try_from(reader.buffer_position()).map_err(|_e| invalid("size"))?;
        match event {
            Event::Empty(ref element) if element.local_name().as_ref() == b"Default" => {
                let unused = element
                    .checked_attributes()
                    .flatten()
                    .find(|attribute| attribute.key.as_ref() == b"Extension")
                    .and_then(|attribute| {
                        std::str::from_utf8(&attribute.value)
                            .ok()
                            .map(str::to_ascii_lowercase)
                    })
                    .is_some_and(|extension| dropped.contains(&extension));
                if unused {
                    splice.replace(start..end, String::new());
                    changed = true;
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if changed {
        let replacement = splice.apply(xml, usize::MAX)?;
        let expected = current.bytes().to_vec();
        candidate.try_replace_content_types_bytes(
            &expected,
            std::sync::Arc::new(replacement),
            limits,
        )?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn vml_shapes_are_found_by_id() {
        let vml = br#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="o"><o:shapelayout/><v:shapetype id="t"/><v:shape id="a"><v:imagedata o:relid="rId1"/></v:shape><v:shape o:spid="b"/></xml>"#;
        let (found, shapes) = vml_shapes(vml, &["a", "b"]).unwrap();
        assert_eq!(shapes, 2);
        assert_eq!(found.len(), 2);
        assert!(vml[found[0].clone()].starts_with(br#"<v:shape id="a">"#));
        assert!(vml[found[0].clone()].ends_with(b"</v:shape>"));
        assert_eq!(&vml[found[1].clone()], br#"<v:shape o:spid="b"/>"#);
        let (found, shapes) = vml_shapes(vml, &["c"]).unwrap();
        assert!(found.is_empty());
        assert_eq!(shapes, 2);
        assert!(vml_shapes(b"<xml><v:shape id=\"a\"><br></v:shape></xml>", &["a"]).is_err());
    }
}
