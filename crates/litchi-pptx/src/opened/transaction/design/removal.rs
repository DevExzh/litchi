//! Detach one catalog entry. The OPC graph decides which themes, layouts,
//! pictures and other dependencies still have an owner.
use super::{Edit, ct, invalid};
use crate::parts::{PresentationPart, SlideLayoutPart};
use crate::{Error, Result};
use litchi_core::edit::RefusalKind;
use litchi_opc::BrokenTarget;

fn blocked(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedContent, "remove_design", reason)
}

impl Edit {
    /// Remove the selected layout or master, or return the one-based slide
    /// numbers using it without changing the presentation.
    ///
    /// # Errors
    /// A master must remain. Other references must survive the removal.
    #[doc(hidden)]
    pub fn remove_unused_design(&mut self) -> Result<Vec<usize>> {
        let part = self
            .design
            .as_ref()
            .ok_or_else(|| invalid("select a master or layout first"))?;
        let users = self.design_users(part, None)?;
        if !users.is_empty() {
            return Ok(users);
        }
        let package = &self.working;
        let target = &part.part_name;
        let (owner, ids, tag) = if part.content_type == ct::PML_SLIDE_LAYOUT {
            let master = SlideLayoutPart::from_part(package.get_part(target)?)?.master(package)?;
            (master.part(), master.layout_references()?, "sldLayoutId")
        } else {
            let root = PresentationPart::from_package(package)?;
            let ids = root.slide_master_references()?;
            if ids.len() <= 1 {
                return Err(blocked(
                    "PowerPoint requires one slide master. Add another master before removing this one.",
                ));
            }
            (root.part(), ids, "sldMasterId")
        };
        let conflict = || {
            blocked(
                "Another reference uses this master or layout. Remove the reference in PowerPoint first.",
            )
        };
        let mut selected = None;
        for id in ids {
            let link = owner.rels().get(&id).ok_or_else(conflict)?;
            if link.target_partname()?.is_equivalent_to(target) && selected.replace(id).is_some() {
                return Err(conflict());
            }
        }
        let id = selected.ok_or_else(conflict)?;
        let xml = crate::master_layout::remove_id_list_entry(owner.blob(), tag, &id)?;
        // An extension or another compatibility branch may use the same edge.
        if super::super::shape_relationship_ids(&xml, owner.rels())?.contains(&id) {
            return Err(conflict());
        }

        let before = package.reachable_parts(BrokenTarget::Skip)?;
        let limits = package.read_limits();
        let rels = package.source_relationships(owner.partname(), limits)?;
        let remaining = rels.without_relationship(&id, limits.max_relationship_xml_bytes())?;
        let mut candidate = self.working.clone();
        candidate.try_replace_relationships(&rels, &remaining, limits)?;
        candidate.get_part_mut(owner.partname())?.set_blob(xml);
        let (_, removed) = candidate.remove_detached_parts(before, BrokenTarget::Skip)?;
        if !removed.contains(target) {
            return Err(conflict());
        }
        // Splice the original manifest once the graph has proved exactly
        // which private parts (including relationship members) disappeared.
        let types = package
            .source_content_types(limits)?
            .without_parts(&removed, limits.max_content_types_bytes())?;
        let current = candidate.source_content_types(limits)?;
        candidate.try_replace_content_types(current.bytes(), &types, limits)?;
        self.working = candidate;
        self.design = None;
        Ok(users)
    }
}
