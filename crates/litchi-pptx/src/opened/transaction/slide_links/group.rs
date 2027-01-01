//! A single opened patch for consecutive removals with ordinary slide jumps.
//! A declined group is discarded and retried through the single-slide planner.
use super::super::{Commit, Working, shape_batch::Remaining};
use super::{Edit, change_jumps, jump_ids, rt};
use crate::opened::{remove_plan, sections, xml};
use crate::presentation::owned_parts;
use std::collections::{BTreeMap, HashSet};

impl Edit {
    /// Try removing current slide ordinals in command order on a fresh edit.
    /// The returned warning lists have one entry per command.
    #[doc(hidden)]
    pub fn try_remove_linked_slides(
        mut self,
        positions: &[usize],
    ) -> Option<(Commit, Vec<Vec<String>>)> {
        self.ensure_ready().ok()?;
        if !matches!(self.working, Working::Deferred(_))
            || positions.len() < 2
            || positions.len() > self.slides.len()
        {
            return None;
        }
        let source = self.source.as_ref()?;
        let root = &source.presentation_name;
        let package = source.package.as_ref();
        let main = package.get_part(root).ok()?;
        if sections::present(main.blob())
            || memchr::memmem::find(main.blob(), b"custShow").is_some()
        {
            return None;
        }
        source.admit_removal().ok()?;
        crate::master_layout::validate_master_layout_graph(package).ok()?;
        let mut order = Remaining::new(self.slides.len());
        let mut selected = vec![false; self.slides.len()];
        let mut steps = Vec::with_capacity(positions.len());
        let mut ids = HashSet::new();
        let mut deleted = Vec::with_capacity(positions.len());
        let presentation = crate::Presentation::new(
            crate::parts::PresentationPart::from_part(main).ok()?,
            package,
        );
        let registered = presentation.slide_layouts().ok()?;
        let layouts: HashSet<_> = registered
            .iter()
            .map(|layout| layout.part().part().partname().as_str())
            .collect();
        // Check source payloads before cloning the working graph. Commit
        // admits the exact patch, including relationship and metadata bytes.
        let mut room = source
            .limits
            .max_patch_bytes()
            .checked_sub(main.blob().len())?;
        let mut dependents = false;
        for &at in positions {
            let index = order.remove(at)?;
            selected[index] = true;
            steps.push((index, order.get(at)));
            let slide = &self.slides[index];
            let part = package.get_part(&slide.part_name).ok()?;
            room = room.checked_sub(part.blob().len())?;
            crate::parts::validate_content_type(part, super::ct::PML_SLIDE).ok()?;
            remove_plan::validate_removal_slide_surface(part.blob()).ok()?;
            let layout = remove_plan::dependency_free_layout(package, part).ok()?;
            if !layouts.contains(layout.as_str()) {
                return None;
            }
            dependents |= owned_parts::may_own(part.rels());
            deleted.push(slide.part_name.clone());
            ids.insert(source.slides[index].relationship_id.as_str());
        }
        remove_plan::validate_presentation_bindings(
            main.blob(),
            &|id| ids.contains(id),
            positions.len(),
            true,
        )
        .ok()?;
        let updated = xml::remove_slide_bindings(main.blob(), &self.slides, &selected).ok()?;
        let mut budget = source.limits.max_parts().checked_mul(16)?;
        let owned = if dependents {
            owned_parts::Graph::from_opc(package, budget)
                .ok()?
                .owned_by_all(&deleted)
                .ok()?
        } else {
            owned_parts::Owned::none()
        };
        for part in owned.parts() {
            room = room.checked_sub(package.get_part(part).ok()?.blob().len())?;
        }
        let key = |name: &litchi_opc::PackURI| name.as_str().to_ascii_lowercase();
        let mut index = BTreeMap::new();
        for (i, s) in self.slides.iter().enumerate() {
            index.insert(key(&s.part_name), i);
        }
        let mut incoming = vec![Vec::new(); self.slides.len()];
        let mut owners = 0;
        for part in std::iter::once(None).chain(package.iter_parts().map(Some)) {
            let rels = part.map_or(package.rels(), |p| p.rels());
            budget = budget.checked_sub(rels.len())?;
            let mut charged = false;
            for rel in rels.iter().filter(|r| !r.is_external()) {
                if rel.target_query().is_some() || rel.target_fragment().is_some() {
                    return None;
                }
                let target = rel.target_partname().ok()?;
                let Some(&to) = index.get(&key(&target)) else {
                    // Never lose a jump whose destination could not be resolved.
                    if crate::parts::is_relationship_type(rel.reltype(), rt::SLIDE, "slide") {
                        return None;
                    }
                    continue;
                };
                if !selected[to] {
                    continue;
                }
                let from = part?.partname();
                if !crate::parts::is_relationship_type(rel.reltype(), rt::SLIDE, "slide") {
                    return None;
                }
                if from == root && rel.r_id() == self.slides[to].relationship_id {
                    owners += 1;
                } else if let Some(&sender) = index.get(&key(from)) {
                    if !selected[sender] && !charged {
                        room = room.checked_sub(package.get_part(from).ok()?.blob().len())?;
                        charged = true;
                    }
                    incoming[to].push(sender);
                } else if part?.content_type() != super::ct::PML_NOTES_SLIDE
                    || !owned.contains(from)
                    || !package.get_part(&target).ok()?.rels().iter().any(|r| {
                        !r.is_external()
                            && r.reltype() == rt::NOTES_SLIDE
                            && r.target_partname().is_ok_and(|n| n.is_equivalent_to(from))
                    })
                {
                    return None;
                }
            }
        }
        if owners != positions.len() {
            return None;
        }
        drop(index);
        let limit = self.semantic_limits().shape().output_bytes();
        let mut warnings = Vec::with_capacity(positions.len());
        let mut order = Remaining::new(self.slides.len());
        for (&at, (to, next)) in positions.iter().zip(steps) {
            let mut senders = std::mem::take(&mut incoming[to]);
            senders.sort_unstable();
            senders.dedup();
            let mut messages = Vec::new();
            for from in senders {
                if !order.contains(from) {
                    continue;
                }
                if from == to {
                    messages.push(format!("Removed a self-link on slide {}.", at + 1));
                    continue;
                }
                let owner = self
                    .working
                    .get_part_mut(&self.slides[from].part_name)
                    .ok()?;
                if memchr::memmem::find(owner.blob(), b"AlternateContent").is_some() {
                    return None;
                }
                let jumps = jump_ids(owner.rels(), &self.slides[to]).ok()?;
                if jumps.is_empty() {
                    continue;
                }
                let place = format!("slide {}", order.rank(from) + 1);
                change_jumps(
                    owner,
                    &jumps,
                    [next.map(|n| &self.slides[n].part_name), None],
                    &[],
                    (&place, at),
                    limit,
                    &mut messages,
                )
                .ok()?;
                if let Some(next) = next
                    && jumps.iter().any(|id| owner.rels().get(id).is_some())
                {
                    incoming[next].push(from);
                }
            }
            warnings.push(messages);
            order.remove(at)?;
        }
        let part = self.working.get_part_mut(root).ok()?;
        for id in &ids {
            part.rels_mut().remove(id)?;
        }
        part.set_blob(updated);
        deleted.extend_from_slice(owned.parts());
        if self.working.remove_parts(&deleted) != deleted.len() {
            return None;
        }
        let mut removed = selected.iter();
        self.slides.retain(|_| removed.next() == Some(&false));
        Some((self.commit().ok()?, warnings))
    }
}
