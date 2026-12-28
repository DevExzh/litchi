//! Transfer a direct drawing with its contained objects, connections and timing.
use super::{
    Edit, Snapshot, animation, collect_routable_shape_ids, collect_transfer_shape_ids, copy,
    ensure_shape_id, invalid, placeholders, plan_shape_identity_transfer, plan_transfer_roots,
    publish_transfer, resolve_snapshot_slide, shape_id_floor, shape_relationship_ids,
    shape_transfer_refusal,
};
use crate::opened::{copy_plan, xml};
use crate::{Error, Result};
use std::collections::{BTreeSet, HashMap, VecDeque};

// Only the public transfer operation needs to inspect the namespaces of
// both presentations. Keep that decision out of same-file copy callers.
type PlainTransfer = fn(&[u8], &mut dyn Iterator<Item = std::ops::Range<usize>>, &[u8]) -> bool;

#[derive(Clone, Copy)]
pub(crate) enum Mode {
    Copy([Option<i64>; 4]),
    Transfer(PlainTransfer),
}

impl Edit {
    pub(super) fn transfer_shape_inner(
        &mut self,
        source: &Snapshot,
        source_slide: crate::slide::Selector<'_>,
        source_shape: crate::shape::Key<'_>,
        destination_slide: crate::slide::Selector<'_>,
        mode: Mode,
    ) -> Result<u32> {
        let duplicate = matches!(mode, Mode::Copy(_));
        let source_slide = resolve_snapshot_slide(source, source_slide)?;
        let destination = self.resolve_slide(destination_slide)?;
        let mut candidate = self.working.clone();
        let transfer = Transfer {
            source: &source.package,
            source_limits: source.semantic_limits(),
            limits: self.semantic_limits(),
            max_parts: self.source_ref()?.limits.max_parts(),
            reserved: super::transfer_reservations(&self.working),
        };
        let (shape_id, copied_timing) = transfer.stage(
            &source_slide,
            &destination,
            source_shape,
            mode,
            &mut candidate,
        )?;
        self.working = candidate;
        if copied_timing || duplicate {
            self.preserve_timing(&destination.part_name);
        }
        Ok(shape_id)
    }
}

pub(crate) struct Transfer<'a> {
    pub source: &'a litchi_opc::OpcPackage,
    pub source_limits: crate::open_options::SemanticLimits,
    pub limits: crate::open_options::SemanticLimits,
    pub max_parts: usize,
    pub reserved: std::collections::HashSet<crate::parts::PartNameKey>,
}

impl Transfer<'_> {
    pub(crate) fn stage(
        self,
        source_slide: &super::Slide,
        destination: &super::Slide,
        source_shape: crate::shape::Key<'_>,
        mode: Mode,
        candidate: &mut litchi_opc::OpcPackage,
    ) -> Result<(u32, bool)> {
        let duplicate = matches!(mode, Mode::Copy(_));
        let source_owner = self.source.get_part(&source_slide.part_name)?;
        let source_shape_limits = self.source_limits.shape();
        let source_scene = crate::shape::Scene::read(source_owner.blob(), source_shape_limits)?;
        let key = source_shape;
        let shape = source_scene.shape(key)?;
        let source_roots: Vec<_> = source_scene.roots().collect();
        let selected_root = source_roots
            .iter()
            .position(|root| root.common().index() == shape.common().index());
        let Some(selected_root) = selected_root else {
            return Err(shape_transfer_refusal(
                crate::ShapeTransferRefusal::NestedShape,
                "transfer requires the selected shape's top-level owner",
            ));
        };
        let mut root_by_shape_id = HashMap::new();
        for (root_index, root) in source_roots.iter().copied().enumerate() {
            // Same-file copies never import another top-level owner. Its
            // identifiers cannot be endpoints inside the selected drawing.
            if duplicate && root_index != selected_root {
                continue;
            }
            let mut root_ids = BTreeSet::new();
            collect_routable_shape_ids(root, &mut root_ids)?;
            for shape_id in root_ids {
                if root_by_shape_id.insert(shape_id, root_index).is_some() {
                    return Err(invalid(
                        "opened-presentation source slide repeats a shape identity",
                    ));
                }
            }
        }
        let mut pending = VecDeque::from([selected_root]);
        let mut included_roots = BTreeSet::new();
        let mut planned_roots = Vec::new();
        let mut source_shape_ids = BTreeSet::new();
        let mut relationship_ids = BTreeSet::new();
        while let Some(root_index) = pending.pop_front() {
            if !included_roots.insert(root_index) {
                continue;
            }
            if included_roots.len() > self.max_parts {
                return Err(Error::Limit {
                    kind: crate::opened::LimitKind::Parts,
                    observed: included_roots.len(),
                    maximum: self.max_parts,
                });
            }
            let root = source_roots
                .get(root_index)
                .copied()
                .ok_or_else(|| invalid("opened-presentation transferred shape root disappeared"))?;
            collect_transfer_shape_ids(root, &mut source_shape_ids)?;
            // Discover the complete root set from the original fragments
            // before choosing a single transfer route for all of them.
            let span = crate::tag::shape::selected_raw_span_for_shape(
                source_owner.blob(),
                &source_scene,
                root,
            )?;
            // An active fallback is only a projection of the drawing.
            let span = if duplicate {
                xml::drawing_span(source_owner.blob(), span)?
            } else {
                span
            };
            let fragment = xml::span_bytes(source_owner.blob(), span.clone())?;
            relationship_ids.extend(shape_relationship_ids(fragment, source_owner.rels())?);
            for connected_id in xml::connector_connection_ids(fragment)? {
                let endpoint_root =
                    root_by_shape_id
                        .get(&connected_id)
                        .copied()
                        .ok_or_else(|| {
                            shape_transfer_refusal(
                                crate::ShapeTransferRefusal::UnresolvedConnectorEndpoint,
                                "connector endpoint does not identify a transferable source shape",
                            )
                        })?;
                if duplicate && endpoint_root != selected_root {
                    return Err(Error::shape_transfer_refused(
                        crate::ShapeTransferRefusal::UnresolvedConnectorEndpoint,
                    ));
                }
                pending.push_back(endpoint_root);
            }
            planned_roots.push((root_index, root, span));
        }
        planned_roots.sort_unstable_by_key(|(root_index, _, _)| *root_index);
        let source_shape_id = shape.id().ok_or_else(|| {
            shape_transfer_refusal(
                crate::ShapeTransferRefusal::MissingIdentity,
                "selected shape has no non-visual identity",
            )
        })?;
        if !source_shape_ids.contains(&source_shape_id) {
            return Err(invalid(
                "opened-presentation transferred root identity is absent from its XML",
            ));
        }
        let mut roots = Vec::new();
        let mut relationships = Vec::new();
        for relationship_id in relationship_ids {
            let relationship = source_owner.rels().get(&relationship_id).ok_or_else(|| {
                invalid("opened-presentation transferred shape relationship is missing")
            })?;
            if !(relationship.is_external()
                || duplicate && copy_plan::graph::shared(relationship.reltype()))
            {
                roots.push(relationship.target_partname()?);
            }
            relationships.push(relationship.clone());
        }
        let mapping = plan_transfer_roots(
            self.source,
            self.reserved,
            &roots,
            self.max_parts,
            duplicate,
        )?;

        publish_transfer(self.source, candidate, &mapping)?;
        let destination_xml = candidate.get_part(&destination.part_name)?.blob();
        let destination_scene = crate::shape::Scene::read(destination_xml, self.limits.shape())?;
        let destination_len = destination_scene.len();
        let plain = match mode {
            Mode::Copy(_) => true,
            Mode::Transfer(check) => check(
                source_owner.blob(),
                &mut planned_roots.iter().map(|(_, _, span)| span.clone()),
                destination_xml,
            ),
        };
        let floor = if plain {
            let source_conformance = crate::media_parts::edit_conformance(
                source_owner.blob(),
                self.source_limits.media_parts(),
                self.source.read_limits(),
            )?;
            if source_conformance
                != crate::media_parts::edit_conformance(
                    destination_xml,
                    self.limits.media_parts(),
                    candidate.read_limits(),
                )?
            {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedContent,
                    "transfer_shape",
                    "shape transfer requires matching source and destination slide namespaces",
                ));
            }
            shape_id_floor(&destination_scene, destination_xml)?
        } else {
            destination_scene
                .iter()
                .filter_map(crate::shape::Shape::id)
                .max()
                .unwrap_or(1)
        };
        let floor = if duplicate {
            floor.max(source_shape_ids.last().copied().unwrap_or_default())
        } else {
            floor
        };
        let shape_id_mapping = plan_shape_identity_transfer(floor, &source_shape_ids)?;
        let shape_id = *shape_id_mapping.get(&source_shape_id).ok_or_else(|| {
            invalid("opened-presentation transferred root identity mapping disappeared")
        })?;
        let mut relationship_mapping = HashMap::new();
        for relationship in relationships {
            let target = if relationship.is_external() {
                relationship.target_ref().to_owned()
            } else {
                let source_target = relationship.target_partname()?;
                let copied_target = if duplicate && copy_plan::graph::shared(relationship.reltype())
                {
                    &source_target
                } else {
                    mapping.get(&source_target).ok_or_else(|| {
                        invalid("opened-presentation transferred shape dependency is missing")
                    })?
                };
                copied_target.relative_ref(destination.part_name.base_uri())
            };
            let owner = candidate.get_part_mut(&destination.part_name)?;
            let new_id = if duplicate && relationship.is_external() {
                owner.relate_to_ext(&target, relationship.reltype())
            } else {
                owner.relate_to(&target, relationship.reltype())
            };
            relationship_mapping.insert(relationship.r_id().to_owned(), new_id);
        }
        let mut xml = candidate.get_part(&destination.part_name)?.blob().to_vec();
        for (_root_index, root, span) in planned_roots {
            let root_source_id = root.id().ok_or_else(|| {
                invalid("opened-presentation transferred root has no non-visual identity")
            })?;
            let root_destination_id = shape_id_mapping.get(&root_source_id).ok_or_else(|| {
                invalid("opened-presentation transferred root identity mapping disappeared")
            })?;
            let name = format!(
                "{} Copy {root_destination_id}",
                root.name().unwrap_or("Shape")
            );
            let fragment = if plain {
                litchi_ooxml_common::mce::self_contained_fragment(
                    source_owner.blob(),
                    span.start,
                    span.len(),
                    &litchi_ooxml_common::mce::Limits {
                        max_input_bytes: source_shape_limits.input_bytes(),
                        max_depth: source_shape_limits.depth(),
                        max_output_bytes: self.limits.shape().output_bytes(),
                        ..Default::default()
                    },
                )?
            } else {
                std::borrow::Cow::Borrowed(xml::span_bytes(source_owner.blob(), span)?)
            };
            let fragment = xml::remap_shape_fragment(
                &fragment,
                plain,
                root_source_id,
                &name,
                &shape_id_mapping,
                &relationship_mapping,
            )
            .map_err(|err| {
                if duplicate
                    && matches!(err, Error::Invalid(_))
                    && memchr::memmem::find(&fragment, b"AlternateContent").is_some()
                {
                    xml::alternate_error()
                } else {
                    err
                }
            })?;
            let fragment = if duplicate && memchr::memmem::find(&fragment, b"creationId").is_some()
            {
                copy_plan::identities::rewrite(
                    &fragment,
                    shape_id ^ destination.id.rotate_left(16),
                    copy_plan::identities::Owner::Drawing,
                )?
            } else {
                fragment
            };
            let fragment = match mode {
                Mode::Copy(axes) => copy::placement::place(
                    fragment,
                    source_slide.part_name == destination.part_name,
                    axes,
                    if let Some(ph) = root.placeholder()
                        && root.bounds().is_none()
                    {
                        placeholders::inherited_geometry(
                            self.source,
                            &source_slide.part_name,
                            ph,
                            source_shape_limits,
                        )?
                        .0
                    } else {
                        None
                    },
                    self.limits.shape().output_bytes(),
                )?,
                Mode::Transfer(_) => fragment,
            };
            xml = xml::append_with_placement(
                &xml,
                &fragment,
                self.limits.shape().output_bytes(),
                plain,
            )?;
        }
        let copied_timing = animation::copy(
            source_owner.blob(),
            &mut xml,
            &shape_id_mapping,
            self.limits.animations(),
        )?;
        if plain {
            // Check every copied root and descendant in source order. An ID
            // alone cannot prove the destination still recognizes the text body.
            let published = crate::shape::Scene::read(&xml, self.limits.shape())?;
            // A producer can reuse an ID on an unrelated sibling. The
            // selected subtree occupies a contiguous pre-order range.
            let (first, len) = if duplicate {
                (shape.common().index(), shape_id_mapping.len())
            } else {
                (0, source_scene.len())
            };
            let expected = source_scene
                .iter()
                .skip(first)
                .take(len)
                .filter_map(|shape| {
                    let id = *shape_id_mapping.get(&shape.id()?)?;
                    Some((Some(id), shape.text()))
                });
            let actual = published
                .iter()
                .skip(destination_len)
                .map(|shape| (shape.id(), shape.text()));
            if published.len().checked_sub(destination_len) != Some(shape_id_mapping.len())
                || !expected.eq(actual)
            {
                return Err(invalid(
                    "transferred shapes did not retain their identities and text",
                ));
            }
        } else {
            ensure_shape_id(&xml, shape_id, "transferred shape", self.limits.shape())?;
        }
        candidate
            .get_part_mut(&destination.part_name)?
            .set_blob(xml);

        Ok((shape_id, copied_timing))
    }
}
