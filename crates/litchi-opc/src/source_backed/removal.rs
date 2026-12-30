//! Remove references from an edited part without materializing the ZIP.

use super::{PackURI, PreparedTopology, SourceTopologyPlan};
use std::collections::BTreeSet;

impl PreparedTopology {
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
