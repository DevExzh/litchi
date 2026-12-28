//! Copy the private parts of a slide within its presentation. The layout,
//! notes master, media and slide links stay in the same package. Each copy
//! gets its own notes page, charts, workbooks and comment parts. PowerPoint
//! keeps the comment and reply identifiers inside those parts.
use super::{
    Error, HashMap, OpcPackage, OpcPart, Result, Snapshot, TargetMode, ct, graph, invalid,
};
use crate::opened::{sections, xml};
use litchi_opc::PackURI;

pub(crate) struct Deck<'a> {
    pub package: &'a OpcPackage,
    pub presentation_name: &'a PackURI,
    pub slides: &'a [super::Slide],
    pub limits: crate::opened::Limits,
    pub reserved: std::collections::HashSet<crate::parts::PartNameKey>,
}

pub(in crate::opened) fn stage(
    source: &Snapshot,
    output: &mut OpcPackage,
    position: usize,
    copies: &[usize],
    fixed_index: bool,
    planned: Option<(&[super::Part], bool)>,
) -> Result<(u32, String)> {
    let (planned, keep_order) = match planned {
        Some((parts, order)) => (Some(parts), order),
        None => {
            super::reject_unknown_non_part_members(&source.package, "slide copy")?;
            (
                None,
                crate::master_layout::package::validate_copy_destination(&source.package)?,
            )
        },
    };
    if keep_order {
        output
            .get_part_mut(&source.presentation_name)?
            .rels_mut()
            .keep_source_order();
    }
    Deck {
        package: &source.package,
        presentation_name: &source.presentation_name,
        slides: &source.slides,
        limits: source.limits,
        reserved: source
            .package
            .iter_parts()
            .map(|p| super::PartNameKey::from(p.partname()))
            .collect(),
    }
    .stage(output, position, copies, fixed_index, planned)
}

impl Deck<'_> {
    pub(crate) fn stage(
        &self,
        output: &mut OpcPackage,
        position: usize,
        copies: &[usize],
        fixed_index: bool,
        planned: Option<&[super::Part]>,
    ) -> Result<(u32, String)> {
        let package = self.package;
        let main = package.get_part(self.presentation_name)?;
        let maximum = self.limits.max_patch_bytes();
        let mut bytes = main.blob().len().saturating_mul(2);
        let count = self.slides.len();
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
        super::validate_slide_ids(self.slides)?;
        let mut id = super::next_slide_id(self.slides)?;
        let referenced =
            crate::opened::transaction::shape_relationship_ids(main.blob(), main.rels())?;
        let mut rel_number = 0u32;
        let mut used: std::collections::HashSet<_> = self.slides.iter().map(|s| s.id()).collect();
        let mut additions = Vec::with_capacity(copies.len());
        let mut number = 0usize;
        let reserved = &self.reserved;
        for &index in copies {
            let slide = self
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
                            copy_refusal(main.blob()),
                        ),
                        other => other,
                    },
                )?;
            }
            let names = if let Some(parts) = planned {
                parts.iter().map(|p| p.source.clone()).collect()
            } else {
                graph::dependencies(
                    std::slice::from_ref(slide.part_name()),
                    self.limits.max_parts(),
                    true,
                    &|name| Ok(package.get_part(name)?.rels()),
                )?
            };
            let total = output.part_count().saturating_add(names.len());
            if total > self.limits.max_parts() {
                return Err(Error::Limit {
                    kind: crate::opened::LimitKind::Parts,
                    observed: total,
                    maximum: self.limits.max_parts(),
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
                if original.content_type() == ct::DML_DIAGRAM_DATA {
                    clear_missing_cache(package, slide.part_name(), &mut copied)?;
                }
                output.try_add_part(Box::new(copied))?;
            }
            output
                .get_part_mut(self.presentation_name)?
                .rels_mut()
                .try_add_relationship(
                    rel.reltype().to_owned(),
                    mapping[slide.part_name()].relative_ref(self.presentation_name.base_uri()),
                    rid.clone(),
                    TargetMode::Internal,
                )?;
            additions.push((id, rid));
        }
        if fixed_index {
            additions.reverse();
        }
        let mut xml = xml::insert_copies(main.blob(), self.slides, position, &additions)?;
        if sections::present(&xml) {
            let mut order: Vec<_> = self.slides.iter().map(|s| s.id).collect();
            for (i, (id, _)) in additions.iter().enumerate() {
                order.insert(position + i, *id);
                xml = sections::place(&xml, &order, position + i)?.unwrap_or(xml);
            }
        }
        output.get_part_mut(self.presentation_name)?.set_blob(xml);
        Ok(additions.swap_remove(0))
    }
}

/// Presentation relationship order determines the fallback theme. Append
/// the entire batch in one splice, before any reversal of the slide list.
pub(in crate::opened) fn append_slide_links(
    output: &mut OpcPackage,
    owner: &PackURI,
    links: Vec<(&str, String, String)>,
) -> Result<()> {
    if output.has_retained_relationship_member(owner) {
        let limits = output.read_limits();
        let before = output.source_relationships(owner, limits)?;
        let edits: Vec<_> = links
            .iter()
            .map(|(kind, target, id)| (*kind, target.as_str(), id.as_str(), TargetMode::Internal))
            .collect();
        let after = before.with_relationships(&edits, limits.max_relationship_xml_bytes())?;
        output.try_replace_relationships(&before, &after, limits)?;
    } else {
        // Authored packages have no source member. The projected source
        // editor also stages its own append over the original archive.
        let rels = output.get_part_mut(owner)?.rels_mut();
        for (kind, target, id) in links {
            rels.try_add_relationship(kind.to_owned(), target, id, TargetMode::Internal)?;
        }
    }
    Ok(())
}

fn clear_missing_cache(
    package: &OpcPackage,
    slide: &PackURI,
    data: &mut super::BlobPart,
) -> Result<()> {
    use litchi_drawingml::diagram::{Limits, MS_DIAGRAM_DRAWING_REL, edit};
    let rels = package.get_part(slide)?.rels();
    if !rels.iter().any(|r| {
        r.reltype() == MS_DIAGRAM_DRAWING_REL
            && r.target_partname()
                .is_ok_and(|n| !package.contains_part(&n))
    }) {
        return Ok(());
    }
    let limits = Limits::default();
    if let Some(id) = edit::Outline::read(data.blob(), &limits)?.drawing_relationship
        && let Some(rel) = rels.get(&id)
        && rel.reltype() == MS_DIAGRAM_DRAWING_REL
        && !package.contains_part(&rel.target_partname()?)
    {
        data.set_blob(edit::set_drawing_reference(data.blob(), None, &limits)?);
    }
    Ok(())
}

// Some producers also set unsupported attributes before the list itself.
// Inspect the owner only on refusal so the diagnostic can name the feature.
fn copy_refusal(xml: &[u8]) -> &'static str {
    use quick_xml::{events::Event, reader::NsReader};
    let mut reader = NsReader::from_reader(xml);
    while let Ok((namespace, event)) = reader.read_resolved_event() {
        match event {
            Event::Start(tag) | Event::Empty(tag) if xml::is_presentation_namespace(&namespace) => {
                match tag.local_name().as_ref() {
                    b"embeddedFontLst" => {
                        return "cannot copy slides in a presentation with embedded fonts";
                    },
                    b"custDataLst" => {
                        return "cannot copy slides in a presentation with custom data";
                    },
                    _ => {},
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    "cannot copy the slide while preserving the presentation's slide list"
}
