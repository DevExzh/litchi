//! Remove references from an edited part without materializing the ZIP.

use super::{
    ChangedOverlayPayload, ChangedOverlayTarget, OpcPackage, PackURI, PreparedTopology, Result,
    SourceTopologyPlan, overlay_unavailable,
};
use std::collections::BTreeSet;

impl PreparedTopology {
    /// A later owning edit must retain the new metadata alongside the
    /// physical source members it will replace during publication.
    pub(super) fn retain_removal_metadata(&self, package: &mut OpcPackage) -> Result<()> {
        let graph = self.state.effective_data();
        let changed = |name: &str| {
            self.state.changed.iter().find_map(|overlay| {
                if let ChangedOverlayTarget::Member(member) = &overlay.target
                    && member == name
                    && let ChangedOverlayPayload::Shared(bytes) = &overlay.replacement
                {
                    return Some(bytes.clone());
                }
                None
            })
        };
        if let Some(types) = &graph.content_types
            && let Some(bytes) = changed(&self.package.catalog.content_types_member)
        {
            package.retain_content_types_manifest(bytes, types.clone());
        }
        for part in &graph.parts {
            let Some(links) = &part.relationships else {
                continue;
            };
            let name = part.partname(&self.package);
            let uri = name.rels_uri().map_err(super::OpcError::InvalidPackUri)?;
            if let Some(current) = changed(uri.membername()) {
                let original = self
                    .package
                    .relationships_data_for_with_limit(
                        name,
                        self.package.limits.max_relationship_xml_bytes(),
                    )?
                    .ok_or_else(|| overlay_unavailable("missing original relationships member"))?;
                package.rebind_removed_relationships(name, original.into_arc()?, current, links)?;
            }
        }
        Ok(())
    }

    /// Drop the selected relationships and parts only they reached. The
    /// original archive supplies the inverse, including omitted members.
    /// Returns no candidate when a bounded plan cannot express the edit.
    #[doc(hidden)]
    pub fn try_release_relationships(
        &self,
        owner: &PackURI,
        ids: &BTreeSet<String>,
    ) -> Option<Self> {
        if self.is_noop() || self.is_managed() || !self.state.retained().can_replay_removals {
            return None;
        }
        if self.state.effective_data().package_relationships.is_some() {
            return None;
        }
        let source = &self.package;
        let parts = &source.catalog.parts;
        let mut plan = SourceTopologyPlan::new();
        plan.canonical_removals = true;
        // Rebuild the flat plan against the same physical source, including
        // the effects of earlier items. Never rebase onto an output ZIP.
        let mut present = vec![false; parts.len()];
        let mut edges = vec![Vec::new(); parts.len()];
        let mut pending = Vec::new();
        let mut removed_links = Vec::new();
        for part in &self.state.effective_data().parts {
            let index = part.source_index?;
            present[index] = true;
            let name = &parts[index].partname;
            let current = part.relationships(source);
            for link in parts[index].relationships.iter() {
                let id = link.r_id();
                let removed = current.get(id).is_none() || (name == owner && ids.contains(id));
                if removed {
                    removed_links.push((index, id));
                }
                if !link.is_external() {
                    let target = source.part_index(&link.target_partname().ok()?)?;
                    if removed {
                        pending.push(target);
                    } else {
                        edges[index].push(target);
                    }
                }
            }
        }

        // First mark the entire released subgraph. Then protect everything
        // still reachable from the package or any owner outside that subgraph,
        // including previously unlinked headers. Cycles are visited once.
        let mut detached = vec![false; parts.len()];
        visit(&edges, &mut pending, &mut detached, true);
        pending.push(source.part_index(owner)?);
        for link in self.rels().iter().filter(|link| !link.is_external()) {
            pending.push(source.part_index(&link.target_partname().ok()?)?);
        }
        for (index, targets) in edges.iter().enumerate() {
            if !detached[index] {
                pending.extend_from_slice(targets);
            }
        }
        visit(&edges, &mut pending, &mut detached, false);
        for (index, part) in parts.iter().enumerate() {
            if !present[index] || detached[index] {
                plan.try_remove_part(part.partname.clone()).ok()?;
            }
        }
        // Omitted owners take all their changes with them.
        for part in &self.state.effective_data().parts {
            let index = part.source_index?;
            if detached[index] {
                continue;
            }
            let name = &parts[index].partname;
            if part.replacement.is_some() {
                if let Some(xml) = &part.source_xml {
                    plan.try_replace_source_xml_part(name.clone(), xml.clone())
                        .ok()?;
                } else {
                    plan.try_replace_part_verified(name.clone(), part.xml_proof.clone()?)
                        .ok()?;
                }
            }
        }
        for (index, id) in removed_links {
            if !detached[index] {
                plan.try_remove_relationship(parts[index].partname.clone(), id)
                    .ok()?;
            }
        }
        source.clone().prepare_topology(plan).ok()
    }
}

fn visit(edges: &[Vec<usize>], pending: &mut Vec<usize>, marked: &mut [bool], value: bool) {
    while let Some(index) = pending.pop() {
        if marked[index] != value {
            marked[index] = value;
            pending.extend_from_slice(&edges[index]);
        }
    }
}

// Word also writes a line break after the declaration. Only normalize that
// whitespace and ordering when the rest matches the serializer byte for byte.
// Custom markup and other lexical differences need the source splice.
pub(super) fn same_in_source_order(xml: &[u8], links: &crate::Relationships) -> Result<bool> {
    let mut ordered = links.clone();
    ordered.keep_source_order();
    let compact = ordered.try_to_xml_bytes()?;
    let Some(end) = compact.iter().position(|&b| b == b'>') else {
        return Ok(false);
    };
    let (declaration, body) = compact.split_at(end + 1);
    Ok(xml
        .strip_prefix(declaration)
        .is_some_and(|rest| rest.trim_ascii_start() == body))
}
