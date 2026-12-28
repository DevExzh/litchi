//! Copy the private parts of a slide within its presentation. The layout,
//! notes master, media and slide links stay in the same package. Each copy
//! gets its own notes page, charts, workbooks and comment parts. PowerPoint
//! keeps the comment and reply identifiers inside those parts.
use super::{
    Error, HashMap, OpcPackage, OpcPart, Result, Snapshot, TargetMode, ct, graph, invalid,
};
use crate::opened::{sections, xml};

pub(in crate::opened) fn stage(
    source: &Snapshot,
    output: &mut OpcPackage,
    position: usize,
    copies: &[usize],
    planned: Option<&[super::Part]>,
) -> Result<(u32, String)> {
    let package = source.package.as_ref();
    let main = package.get_part(&source.presentation_name)?;
    let maximum = source.limits.max_patch_bytes();
    let mut bytes = main.blob().len().saturating_mul(2);
    let count = source.slides.len();
    if copies.is_empty() || position > count {
        return Err(Error::SlideIndexOutOfBounds {
            index: position,
            len: count.saturating_add(1),
        });
    }
    if count.saturating_add(copies.len()) > crate::parts::MAX_SLIDES {
        return Err(Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::Slides),
            observed: count.saturating_add(copies.len()),
            maximum: crate::parts::MAX_SLIDES,
        });
    }
    if planned.is_none() {
        super::reject_unknown_non_part_members(package, "slide copy")?;
        super::validate_slide_ids(&source.slides)?;
        crate::master_layout::validate_master_layout_graph(package)?;
    }
    let mut id = super::next_slide_id(&source.slides)?;
    let referenced = crate::opened::transaction::shape_relationship_ids(main.blob(), main.rels())?;
    let mut rel_number = 0u32;
    let mut used: std::collections::HashSet<_> = source.slides.iter().map(|s| s.id()).collect();
    let mut additions = Vec::with_capacity(copies.len());
    let mut number = 0usize;
    let reserved: std::collections::HashSet<_> = package
        .iter_parts()
        .map(|p| super::PartNameKey::from(p.partname()))
        .collect();
    for &index in copies {
        let slide = source
            .slides
            .get(index)
            .ok_or(Error::SlideIndexOutOfBounds { index, len: count })?;
        let rel = main
            .rels()
            .get(&slide.relationship_id)
            .ok_or_else(|| invalid("missing slide relationship"))?;
        id = super::reserve_id(&mut used, id)?;
        let rid = super::reserve_relationship(&mut rel_number, &|r| {
            referenced.contains(r) || main.rels().get(r).is_some()
        })?;
        if additions.is_empty() && planned.is_none() {
            crate::opened::remove_plan::validate_insertion_owner(main.blob(), &rid).map_err(
                |e| match e {
                    Error::Refused(_) => Error::refused(
                        litchi_core::edit::RefusalKind::UnsupportedContent,
                        "copy_slide",
                        "cannot copy the slide while preserving the presentation's slide list",
                    ),
                    other => other,
                },
            )?;
        }
        let names = if let Some(parts) = planned {
            parts.iter().map(|p| p.source.clone()).collect()
        } else {
            graph::dependencies(
                vec![slide.part_name().clone()],
                source.limits.max_parts(),
                true,
                &|name| Ok(package.get_part(name)?.rels()),
            )?
        };
        let total = output.part_count().saturating_add(names.len());
        if total > source.limits.max_parts() {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Parts,
                observed: total,
                maximum: source.limits.max_parts(),
            });
        }
        let mut mapping = HashMap::new();
        if let Some(parts) = planned {
            mapping.extend(parts.iter().map(|p| (p.source.clone(), p.target.clone())));
        } else {
            for name in &names {
                let target = super::next_part_name(
                    name,
                    "copy",
                    &mut number,
                    reserved.len().saturating_add(1),
                    &|candidate| !reserved.contains(&super::PartNameKey::from(candidate)),
                )?;
                mapping.insert(name.clone(), target);
            }
        }
        for name in &names {
            let original = package.get_part(name)?;
            bytes = super::checked_plan_bytes(bytes, original)?;
            if bytes > maximum {
                return Err(Error::Limit {
                    kind: crate::opened::LimitKind::PatchBytes,
                    observed: bytes,
                    maximum,
                });
            }
            let mut copied = graph::part(original, &mapping[name], &mapping)?;
            if planned.is_none()
                && original.content_type() == ct::PML_SLIDE
                && memchr::memmem::find(original.blob(), b"creationId").is_some()
            {
                copied.set_blob(super::identities::rewrite(
                    original.blob(),
                    id,
                    super::identities::Owner::Slide,
                )?);
            }
            output.try_add_part(Box::new(copied))?;
        }
        output
            .get_part_mut(&source.presentation_name)?
            .rels_mut()
            .try_add_relationship(
                rel.reltype().to_owned(),
                mapping[slide.part_name()].relative_ref(source.presentation_name.base_uri()),
                rid.clone(),
                TargetMode::Internal,
            )?;
        additions.push((id, rid));
    }
    let mut xml = xml::insert_copies(main.blob(), &source.slides, position, &additions)?;
    if sections::present(&xml) {
        let mut order: Vec<_> = source.slides.iter().map(|s| s.id).collect();
        for (i, (id, _)) in additions.iter().enumerate() {
            order.insert(position + i, *id);
            xml = sections::place(&xml, &order, position + i)?.unwrap_or(xml);
        }
    }
    output
        .get_part_mut(&source.presentation_name)?
        .set_blob(xml);
    Ok(additions.swap_remove(0))
}
