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
        if self.is_noop() || self.is_managed() || !self.state.retained().removals_only {
            return None;
        }
        if self.state.effective_data().package_relationships.is_some() {
            return None;
        }
        let source = &self.package;
        let parts = &source.catalog.parts;
        let mut plan = SourceTopologyPlan::new();
        // Rebuild the flat plan against the same physical source, including
        // the effects of earlier items. Never rebase onto an output ZIP.
        let mut present = vec![false; parts.len()];
        let mut candidates = vec![false; parts.len()];
        let mut kept = Vec::new();
        for part in &self.state.effective_data().parts {
            let index = part.source_index?;
            present[index] = true;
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
            let current = part.relationships(source);
            for link in parts[index].relationships.iter() {
                let id = link.r_id();
                if current.get(id).is_none() || (name == owner && ids.contains(id)) {
                    plan.try_remove_relationship(name.clone(), id).ok()?;
                    if !link.is_external() {
                        candidates[source.part_index(&link.target_partname().ok()?)?] = true;
                    }
                } else if !link.is_external() {
                    kept.push(source.part_index(&link.target_partname().ok()?)?);
                }
            }
        }
        // Every other owner counts, even an unlinked header or custom part.
        for link in self.rels().iter().filter(|link| !link.is_external()) {
            kept.push(source.part_index(&link.target_partname().ok()?)?);
        }
        for index in kept {
            candidates[index] = false;
        }
        for (index, part) in parts.iter().enumerate() {
            // Let the full graph editor handle dependent subgraphs.
            if candidates[index] && !part.relationships.is_empty() {
                return None;
            }
            if !present[index] || candidates[index] {
                plan.try_remove_part(part.partname.clone()).ok()?;
            }
        }
        source.clone().prepare_topology(plan).ok()
    }
}
