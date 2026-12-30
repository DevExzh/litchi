//! Use the source catalog to load only the selected slides and their private
//! dependencies. The native copy and transfer writers operate on those parts.
//! The OPC publication plan preserves every other compressed member.
use super::{Package, SourceBackedPresentation};
use crate::opened::{
    Limits, Slide, Transfer, TransferMode,
    copy_plan::{duplicate::Deck, graph},
};
use crate::parts::PartNameKey;
use crate::{Error, Result};
use litchi_core::OwnedSource;
use litchi_opc::{BlobPart, OpcPackage, PackURI, Part, SourceBackedPackage, SourceTopologyPlan};
use std::sync::Arc;

impl Package {
    /// Copy one slide or one direct drawing on an unmodified source.
    /// Structural revisions continue through the staged package editor.
    #[doc(hidden)]
    pub fn copy_selected(
        &self,
        from: usize,
        to: usize,
        drawing: Option<(usize, [Option<i64>; 4])>,
        budget: usize,
    ) -> Result<Option<(SourceBackedPresentation, u32, usize)>> {
        if !self.is_pristine() || self.owner.package.execution_context().is_some() {
            return Ok(None);
        }
        self.check()?;
        let opc = &self.owner.package;
        opc.validate_topology_source_boundary()?;
        let root = self.owner._presentation.source_partname();
        let raw = self.root.as_bytes();
        if crate::presentation::transition::presentation_is_protected(
            raw,
            crate::presentation_properties::metadata::protection::Limits::from_source_limits(
                self.owner.limits,
            ),
        )? {
            return Ok(None);
        }
        let limits = Limits::default().with_max_patch_bytes(budget);
        let slides: Vec<_> = self
            .order
            .iter()
            .map(|key| Slide {
                id: key.slide_id,
                relationship_id: key.relationship_id.clone(),
                part_name: key.part_uri.clone(),
                name: String::new(),
            })
            .collect();
        let slide = |index: usize| {
            slides.get(index).ok_or(Error::SlideIndexOutOfBounds {
                index,
                len: slides.len(),
            })
        };
        let input = slide(from)?;
        let mut parts = graph::dependencies(
            std::slice::from_ref(&input.part_name),
            limits.max_parts(),
            true,
            &|name| Ok(opc.part(name)?.rels()),
        )?;
        let mut owner = input.part_name.clone();
        for kind in ["slideLayout", "slideMaster"] {
            let part = opc.part(&owner)?;
            let Some(edge) = part
                .rels()
                .iter()
                .filter(|r| !r.is_external() && r.reltype().rsplit('/').next() == Some(kind))
                .min_by_key(|r| r.source_order_key())
            else {
                return Ok(None);
            };
            owner = edge.target_partname()?;
            if kind == "slideLayout" && drawing.is_none() {
                use crate::presentation::source_cross_copy::{self, LayoutCheck};
                source_cross_copy::registered_source_layout(
                    opc,
                    &opc.part(root)?,
                    raw,
                    &owner,
                    LayoutCheck::Duplicate,
                    None,
                )?;
                break;
            }
            parts.push(owner.clone());
        }
        let changed = if drawing.is_some() {
            slide(to)?.part_name()
        } else {
            root
        };
        if !parts.contains(changed) {
            parts.push(changed.clone());
        }
        let mut selected = OpcPackage::new();
        let mut remaining = budget;
        for name in parts {
            let view = opc.part(&name)?;
            let Some(left) = remaining.checked_sub(view.declared_uncompressed_size()? as usize)
            else {
                return Ok(None);
            };
            remaining = left;
            let mut part = BlobPart::new(
                name,
                view.content_type().to_owned(),
                view.data()?.as_bytes().to_vec(),
            );
            *part.rels_mut() = view.rels().clone();
            selected.try_add_part(Box::new(part))?;
        }
        let reserved = opc
            .iter_parts()
            .map(|p| PartNameKey::from(p.partname()))
            .collect();
        let mut candidate = selected.clone();
        let id = if let Some((index, axes)) = drawing {
            let policy = crate::open_options::selected(self.owner.semantic_limits.as_ref());
            Transfer {
                source: &selected,
                source_limits: policy,
                limits: policy,
                max_parts: limits.max_parts(),
                reserved,
            }
            .stage(
                input,
                slide(to)?,
                index.into(),
                TransferMode::Copy(axes),
                &mut candidate,
            )?
            .0
        } else {
            Deck {
                package: &selected,
                presentation_name: root,
                slides: &slides,
                limits,
                reserved,
            }
            .stage(&mut candidate, to, &[from], false, None)?
            .0
        };
        let plan = plan(opc, &selected, &candidate, changed)?;
        let prepared = opc.clone().prepare_topology(plan)?;
        let mut bytes = Vec::new();
        prepared.publish_to_stream(&mut bytes)?;
        self.check()?;
        let charge = bytes.len();
        if charge > budget {
            return Ok(None);
        }
        let mut options = crate::OpenOptions::default()
            .source_limits(self.owner.limits)
            .cache_limits(opc.cache_limits());
        options.semantic_limits = self.owner.semantic_limits.clone();
        let target = SourceBackedPresentation::from_read_at_with_options(
            Arc::new(OwnedSource::new(bytes)),
            options,
        )?;
        Ok(Some((target, id, charge)))
    }
}

fn plan(
    opc: &SourceBackedPackage,
    before: &OpcPackage,
    after: &OpcPackage,
    changed: &PackURI,
) -> Result<SourceTopologyPlan> {
    let mut plan = SourceTopologyPlan::default();
    for meta in after.iter_parts() {
        let name = meta.partname();
        let added = !before.contains_part(name);
        if !added && name != changed {
            continue;
        }
        let part = after.get_part(name)?;
        if added {
            plan.try_add_imported_part_shared(name.clone(), part.content_type(), part.blob_arc())?;
        } else {
            let xml = opc
                .part(name)?
                .source_xml()?
                .with_replacement_xml(part.blob_arc())?;
            plan.try_replace_source_xml_part(name.clone(), xml)?;
        }
        for edge in part.rels().iter() {
            if !added && before.get_part(name)?.rels().get(edge.r_id()).is_some() {
                continue;
            }
            if edge.is_external() {
                plan.try_add_external_relationship(
                    name.clone(),
                    edge.r_id(),
                    edge.reltype(),
                    edge.target_ref(),
                )?;
            } else {
                if edge.target_query().is_some() || edge.target_fragment().is_some() {
                    return Err(Error::PatchConflict);
                }
                plan.try_add_internal_relationship(
                    name.clone(),
                    edge.r_id(),
                    edge.reltype(),
                    edge.target_partname()?,
                )?;
            }
        }
    }
    Ok(plan)
}
