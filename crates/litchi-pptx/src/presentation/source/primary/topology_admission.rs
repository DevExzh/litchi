//! Strict removal admission against an effective structural catalog.
use super::Package;
use crate::presentation::order::StableSlideKey;
use crate::{Error, Result, SlideRemovalRefusal};
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{PackURI, PreparedTopology, Relationships};

/// A local patch already matched its exact preimage and proved any
/// relationship changes. Check the slide images under the recipient's
/// limits. A previous removal may have taken the last block with it.
pub(super) fn mixed_slide(
    package: &Package,
    key: &StableSlideKey,
    before: &[u8],
    after: &[u8],
) -> Result<bool> {
    use crate::presentation::transition::{SlideMce, admit_source_with_limits};

    let original = package.topology.as_ref().and_then(|revision| {
        let changes = &revision.data.changes;
        let index = changes
            .binary_search_by(|change| change.key.part_uri.as_str().cmp(key.part_uri.as_str()))
            .ok()?;
        let change = &changes[index];
        change.before.as_ref().filter(|_| &change.key == key)
    });
    let has_block = |xml: &[u8]| memchr::memmem::find(xml, b"AlternateContent").is_some();
    if !has_block(before)
        && !has_block(after)
        && !original.is_some_and(|image| has_block(&image.xml))
    {
        return Ok(false);
    }
    let semantic = crate::open_options::selected(package.owner.semantic_limits.as_ref());
    let admit =
        |xml| admit_source_with_limits(xml, "apply", semantic.shape(), semantic.transition());
    let mut mixed = false;
    for xml in [before, after] {
        crate::source_limits::validate_xml_limits(xml, package.owner.limits)?;
        mixed |= admit(xml)? != SlideMce::Plain;
    }
    if !mixed && let Some(image) = original {
        mixed = admit(&image.xml)? != SlideMce::Plain;
    }
    Ok(mixed)
}

pub(super) fn validate(
    package: &Package,
    prepared: &PreparedTopology,
    root: &[u8],
    key: &StableSlideKey,
) -> Result<()> {
    validate_inner(package, prepared, root, key, false)
}

/// Validate an added slide while leaving unrelated opaque/dangling edges in
/// the source graph untouched. Their target identities are still reserved by
/// insertion planning; only an edge that actually targets the new slide can
/// make the candidate ambiguous. Direct removal uses the stricter validator
/// above and continues to reject such source-wide edges.
pub(super) fn validate_insertion(
    package: &Package,
    prepared: &PreparedTopology,
    root: &[u8],
    key: &StableSlideKey,
) -> Result<()> {
    validate_inner(package, prepared, root, key, true)
}

fn validate_inner(
    package: &Package,
    prepared: &PreparedTopology,
    root: &[u8],
    key: &StableSlideKey,
    allow_unrelated_opaque_targets: bool,
) -> Result<()> {
    prepared.check_source()?;
    prepared.check_execution()?;
    let source = &package.owner.package;
    let presentation_uri = package.owner._presentation.source_partname();
    crate::presentation::source_removal::validate_primary_root(
        source,
        presentation_uri,
        root,
        &key.relationship_id,
    )?;
    let presentation = prepared.part(presentation_uri)?;
    if presentation.content_type() != ct::PML_PRESENTATION_MAIN {
        return refuse(
            SlideRemovalRefusal::AmbiguousTopology,
            "unexpected presentation content type",
        );
    }
    let selected = presentation
        .rels()
        .get(&key.relationship_id)
        .ok_or(Error::PatchConflict)?;
    if selected.is_external()
        || !crate::parts::is_relationship_type(selected.reltype(), rt::SLIDE, "slide")
        || selected.target_query().is_some()
        || selected.target_fragment().is_some()
        || !selected.target_partname()?.is_equivalent_to(&key.part_uri)
    {
        return refuse(
            SlideRemovalRefusal::AmbiguousTopology,
            "effective slide binding differs from catalog",
        );
    }
    let slide = prepared.part(&key.part_uri)?;
    if slide.content_type() != ct::PML_SLIDE {
        return refuse(
            SlideRemovalRefusal::UnsupportedRelationship,
            "selected slide has an unexpected content type",
        );
    }
    let layout = crate::opened::removal_layout_edge(slide.rels())?;
    if layout.target_query().is_some() || layout.target_fragment().is_some() {
        return refuse(
            SlideRemovalRefusal::UnsupportedRelationship,
            "selected slide has a non-layout relationship",
        );
    }
    canonical_edge(presentation_uri, selected)?;
    canonical_internal_edges(&key.part_uri, slide.rels())?;
    let owned = if crate::presentation::owned_parts::may_own(slide.rels()) {
        let graph = crate::presentation::owned_parts::Graph::from_prepared(
            prepared,
            crate::presentation::source_removal::relationship_scan_limit(package.owner.limits)?,
        )?;
        let owned = graph.owned_by(&key.part_uri)?;
        graph.require_restorable(&key.part_uri, &owned)?;
        owned
    } else {
        crate::presentation::owned_parts::Owned::none()
    };
    let layout_uri = layout.target_partname()?;
    if !layout_uri.as_str().starts_with("/ppt/slideLayouts/")
        || prepared.part(&layout_uri)?.content_type() != ct::PML_SLIDE_LAYOUT
    {
        return refuse(
            SlideRemovalRefusal::AmbiguousTopology,
            "selected layout has no native layout owner",
        );
    }
    // Structural recipes change only slide Parts and presentation bindings;
    // the master's registered layout graph remains the physical source graph.
    crate::presentation::source_cross_copy::validate_registered_removal_layout(
        source,
        &source.part(presentation_uri)?,
        package.owner._presentation.source_data().as_bytes(),
        &layout_uri,
        source.execution_context().as_ref(),
    )?;
    let data = slide.data()?;
    crate::source_limits::validate_xml_limits(data.as_bytes(), package.owner.limits)?;
    crate::opened::validate_removal_slide_surface(data.as_bytes())?;

    let maximum = package
        .owner
        .limits
        .max_parts()
        .checked_mul(16)
        .ok_or_else(|| Error::Invalid("slide owner scan limit overflow".into()))?;
    let mut scanned = 0usize;
    let mut incoming = 0usize;
    let mut visit = |owner: Option<&PackURI>, relationships: &Relationships| -> Result<()> {
        for relationship in relationships.iter() {
            prepared.check_execution()?;
            scanned = scanned
                .checked_add(1)
                .ok_or_else(|| Error::Invalid("slide owner scan overflow".into()))?;
            if scanned > maximum {
                return Err(Error::Limit {
                    kind: crate::opened::LimitKind::Codec(
                        crate::opened::CodecLimitKind::Relationships,
                    ),
                    observed: scanned,
                    maximum,
                });
            }
            if relationship.is_external() {
                continue;
            }
            let target = relationship.target_partname()?;
            if !target.is_equivalent_to(&key.part_uri) {
                if allow_unrelated_opaque_targets {
                    continue;
                }
                if relationship.target_query().is_some() || relationship.target_fragment().is_some()
                {
                    return refuse(
                        SlideRemovalRefusal::AmbiguousTopology,
                        "internal relationship has a query or fragment",
                    );
                }
                continue;
            }
            if relationship.target_query().is_some() || relationship.target_fragment().is_some() {
                return refuse(
                    SlideRemovalRefusal::AmbiguousTopology,
                    "internal relationship has a query or fragment",
                );
            }
            if owner.is_some_and(|owner| owner.is_equivalent_to(presentation_uri))
                && relationship.r_id() == key.relationship_id
                && crate::parts::is_relationship_type(relationship.reltype(), rt::SLIDE, "slide")
            {
                incoming += 1;
            } else {
                return refuse(
                    SlideRemovalRefusal::SharedOwner,
                    "another owner references selected slide",
                );
            }
        }
        Ok(())
    };
    visit(None, prepared.rels())?;
    for owner in prepared.iter_parts()? {
        // Parts the slide owns leave with it.
        if owned.contains(owner.partname()) {
            continue;
        }
        visit(Some(owner.partname()), owner.rels())?;
    }
    if incoming != 1 {
        return refuse(
            SlideRemovalRefusal::AmbiguousTopology,
            "selected slide must have one presentation owner",
        );
    }
    prepared.check_source()?;
    prepared.check_execution()?;
    Ok(())
}

fn refuse<T>(kind: SlideRemovalRefusal, _detail: &str) -> Result<T> {
    Err(Error::slide_removal_refused(kind))
}

/// Add the typed edges of a restored slide before installing its exact XML
/// image: its one layout edge, its slide jumps, its external edges and its
/// edges to the Parts it owns (the edges
/// [`crate::opened::removal_layout_edge`] admits for
/// removal). OPC's raw-image guard subsequently validates the complete
/// manifest grammar and proves that the image describes these typed edges
/// and no others. Which Parts a restored slide owns is proven again on the
/// prepared candidate.
pub(super) fn stage_layout(
    package: &Package,
    plan: &mut litchi_opc::SourceTopologyPlan,
    owner: &PackURI,
    xml: &[u8],
) -> Result<()> {
    stage_edges(package, plan, owner, xml, true)
}

/// Add the typed edges of a restored dependent Part before installing its exact
/// relationship image.
pub(super) fn stage_dependent_edges(
    package: &Package,
    plan: &mut litchi_opc::SourceTopologyPlan,
    owner: &PackURI,
    xml: &[u8],
) -> Result<()> {
    stage_edges(package, plan, owner, xml, false)
}

fn stage_edges(
    package: &Package,
    plan: &mut litchi_opc::SourceTopologyPlan,
    owner: &PackURI,
    xml: &[u8],
    slide: bool,
) -> Result<()> {
    for (id, kind, part, target) in parse_edges(package, owner, xml, slide)? {
        match part {
            Some(part) => plan.try_add_internal_relationship(owner.clone(), id, kind, part)?,
            None => plan.try_add_external_relationship(owner.clone(), id, kind, target)?,
        }
    }
    Ok(())
}

/// Stage, as typed edges, how a kept Part's relationships image differs from
/// its physical one: an identifier only the physical image has is removed,
/// one only the new image has is added. An identifier both images carry must
/// name the same edge.
pub(super) fn stage_edge_delta(
    package: &Package,
    plan: &mut litchi_opc::SourceTopologyPlan,
    owner: &PackURI,
    physical: &[u8],
    image: &[u8],
) -> Result<()> {
    let physical = parse_edges(package, owner, physical, false)?;
    let image = parse_edges(package, owner, image, false)?;
    for edge in &physical {
        match image.iter().find(|candidate| candidate.0 == edge.0) {
            Some(candidate) if candidate == edge => {},
            Some(_) => return Err(Error::PatchConflict),
            None if edge.2.is_some() => {
                plan.try_remove_relationship(owner.clone(), edge.0.clone())?
            },
            None => plan.try_remove_external_relationship(owner.clone(), edge.0.clone())?,
        }
    }
    for (id, kind, part, target) in image {
        if physical.iter().any(|edge| edge.0 == id) {
            continue;
        }
        match part {
            Some(part) => plan.try_add_internal_relationship(owner.clone(), id, kind, part)?,
            None => plan.try_add_external_relationship(owner.clone(), id, kind, target)?,
        }
    }
    Ok(())
}

/// The edges of a relationships image: identifier, type, the resolved target
/// Part of an internal edge, and the stored target.
pub(super) fn parse_edges(
    package: &Package,
    owner: &PackURI,
    xml: &[u8],
    slide: bool,
) -> Result<Vec<(String, String, Option<PackURI>, String)>> {
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    use quick_xml::events::Event;
    use quick_xml::name::{Namespace, ResolveResult};
    use quick_xml::reader::NsReader;
    crate::source_limits::validate_xml_limits(xml, package.owner.limits)?;
    let amount = xml
        .len()
        .checked_mul(4)
        .and_then(|n| n.checked_add(1024))
        .ok_or_else(|| Error::Invalid("restored relationship workspace overflow".into()))?;
    let context = package.owner.package.execution_context();
    let _reservation = context
        .as_ref()
        .map(|context| {
            context
                .reserve(litchi_core::Resource::Memory, amount as u64)
                .map_err(|error| {
                    Error::Opc(match error {
                        litchi_core::ExecutionError::Cancelled => litchi_opc::OpcError::Cancelled,
                        other => litchi_opc::OpcError::Execution(other),
                    })
                })
        })
        .transpose()?;
    let mut reader = NsReader::from_reader(xml);
    let mut layout = false;
    let mut edges = Vec::new();
    loop {
        package.owner.package.check_execution()?;
        let (namespace, event) = reader
            .read_resolved_event()
            .map_err(|e| Error::Xml(e.to_string()))?;
        match event {
            Event::Start(element) | Event::Empty(element)
                if element.local_name().as_ref() == b"Relationship"
                    && matches!(
                        namespace,
                        ResolveResult::Bound(Namespace(
                            b"http://schemas.openxmlformats.org/package/2006/relationships"
                        ))
                    ) =>
            {
                let mut id = None;
                let mut kind = None;
                let mut target = None;
                let mut external = false;
                for attribute in element.checked_attributes() {
                    let attribute = attribute.map_err(|e| Error::Xml(e.to_string()))?;
                    let value = attribute
                        .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                        .map_err(|e| Error::Xml(e.to_string()))?;
                    match attribute.key.as_ref() {
                        b"Id" => id = Some(value.into_owned()),
                        b"Type" => kind = Some(value.into_owned()),
                        b"Target" => target = Some(value.into_owned()),
                        b"TargetMode" => match value.as_ref() {
                            "Internal" => {},
                            "External" => external = true,
                            _ => {
                                return refuse(
                                    SlideRemovalRefusal::UnsupportedRelationship,
                                    "restored slide edge has an unknown target mode",
                                );
                            },
                        },
                        _ => {},
                    }
                }
                let id = id.ok_or(Error::PatchConflict)?;
                let kind = kind.ok_or(Error::PatchConflict)?;
                let target = target.ok_or(Error::PatchConflict)?;
                if external {
                    edges.push((id, kind, None, target));
                    continue;
                }
                let is_layout = slide
                    && crate::parts::is_relationship_type(&kind, rt::SLIDE_LAYOUT, "slideLayout");
                if target.contains(['?', '#'])
                    || (is_layout && std::mem::replace(&mut layout, true))
                {
                    return refuse(
                        SlideRemovalRefusal::UnsupportedRelationship,
                        "restored slide has unsupported edge",
                    );
                }
                let part = PackURI::from_rel_ref(owner.base_uri(), &target).map_err(Error::Uri)?;
                edges.push((id, kind, Some(part), target));
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if slide && !layout {
        return Err(Error::PatchConflict);
    }
    Ok(edges)
}

/// Typed OPC additions use owner-relative references. Until their raw-image
/// restoration accepts equivalent alternate reference spellings, reject a
/// forward removal that could not be inverted after reopening.
pub(super) fn validate_physical_roundtrip(package: &Package, key: &StableSlideKey) -> Result<()> {
    let source = &package.owner.package;
    let presentation_uri = package.owner._presentation.source_partname();
    let presentation = source.part(presentation_uri)?;
    canonical_edge(
        presentation_uri,
        presentation
            .rels()
            .get(&key.relationship_id)
            .ok_or(Error::PatchConflict)?,
    )?;
    let slide = source.part(&key.part_uri)?;
    crate::opened::removal_layout_edge(slide.rels())?;
    canonical_internal_edges(&key.part_uri, slide.rels())?;
    if !crate::presentation::owned_parts::may_own(slide.rels()) {
        return Ok(());
    }
    let graph = crate::presentation::owned_parts::Graph::from_source(
        source,
        crate::presentation::source_removal::relationship_scan_limit(package.owner.limits)?,
    )?;
    let owned = graph.owned_by(&key.part_uri)?;
    graph.require_restorable(&key.part_uri, &owned)
}

/// Every internal edge of a removed slide is restored as a typed
/// owner-relative edge, so each must already be spelled that way.
fn canonical_internal_edges(owner: &PackURI, relationships: &Relationships) -> Result<()> {
    for relationship in relationships.iter() {
        if !relationship.is_external() {
            canonical_edge(owner, relationship)?;
        }
    }
    Ok(())
}

fn canonical_edge(owner: &PackURI, relationship: &litchi_opc::Relationship) -> Result<()> {
    if relationship.target_ref()
        != relationship
            .target_partname()?
            .relative_ref(owner.base_uri())
    {
        return refuse(
            SlideRemovalRefusal::AmbiguousTopology,
            "primary durable removal requires canonical owner-relative relationship targets",
        );
    }
    Ok(())
}

/// Use the same ownership rules after an eager edit as on a fresh source.
/// A relationship may be used only by the inactive branch of a drawing.
pub(crate) fn release_mixed(
    package: &mut litchi_opc::OpcPackage,
    slide: &PackURI,
    before: &[u8],
    after: &[u8],
) -> Result<()> {
    use crate::presentation::owned_parts::Graph;
    use crate::presentation::source_removal::relationship_scan_limit;

    let limits = package.read_limits();
    let mut edges = Vec::new();
    for rel in package.get_part(slide)?.rels().iter() {
        let target = if rel.is_external() {
            None
        } else {
            Some(rel.target_partname()?)
        };
        edges.push((
            rel.r_id().to_owned(),
            rel.reltype().to_owned(),
            target,
            rel.target_ref().to_owned(),
        ));
    }
    let released = super::topology::released_edges(
        &edges,
        before,
        after,
        &|part| match package.get_part(part) {
            Ok(part) => Ok(Some(part.blob().to_vec())),
            Err(litchi_opc::OpcError::PartNotFound(_)) => Ok(None),
            Err(err) => Err(err.into()),
        },
        &|part| Ok(package.part_metadata(part).is_some()),
    )?;
    if released.is_empty() {
        return Ok(());
    }
    let ids: Vec<_> = released.iter().map(String::as_str).collect();
    let rels = package.source_relationships(slide, limits)?;
    let reduced = rels.without_relationships(&ids, limits.max_relationship_xml_bytes())?;

    let mut targets = Vec::new();
    for (id, _, target, _) in &edges {
        if let Some(target) = target
            && released.contains(id)
            && !edges.iter().any(|(other, _, part, _)| {
                !released.contains(other)
                    && part
                        .as_ref()
                        .is_some_and(|part| part.is_equivalent_to(target))
            })
        {
            targets.push(target.clone());
        }
    }
    if !targets.is_empty() {
        let graph = Graph::from_opc(package, relationship_scan_limit(limits)?)?;
        let owned = graph.released_by(slide, &targets)?;
        // A shared image or a link to another slide can release a
        // relationship without changing the package's content types.
        if !owned.parts().is_empty() {
            let types = package.source_content_types(limits)?;
            let reduced = types.without_parts(owned.parts(), limits.max_content_types_bytes())?;
            package.try_replace_content_types(types.bytes(), &reduced, limits)?;
            for part in owned.parts() {
                package.remove_part(part);
            }
        }
    }
    package.try_replace_relationships(&rels, &reduced, limits)?;
    Ok(())
}
