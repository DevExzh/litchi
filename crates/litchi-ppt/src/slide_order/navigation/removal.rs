//! Resolve jumps against the surviving slide IDs before publishing a removal.
use super::{
    Change, Navigation, SlideRemovals, T, children_of, document_structure, show_lists, wire,
};
use crate::slide_order::{Result, StructuralChange, read_payload_u32};
use std::collections::HashMap;

impl SlideRemovals {
    /// Follow PowerPoint's slide deletion behavior. Without this opt-in,
    /// callers must still explicitly resolve dependencies before commit.
    pub fn follow_successors(&mut self) {
        self.follow = true;
    }
}

impl Navigation {
    pub(in crate::slide_order) fn site_count(&self) -> usize {
        self.sites.len()
    }

    // Only read a label for a shape that owns an affected action.
    pub(in crate::slide_order) fn label_drawing(&mut self, shape: &[u8], first: usize) {
        use crate::odraw::{
            Limits, Record,
            prop::{Id, Props},
        };
        let limits = Limits::default();
        if let Ok(Some(opt)) = super::blank::find_nested(shape, &[0xf00b])
            && let Ok((record, _)) = Record::parse(opt, 0, limits)
            && let Ok(props) = Props::parse(&record, limits)
            && let Some(name) = props
                .get_binary(Id::GroupName)
                .and_then(crate::odraw::utf16z_string)
        {
            let name = std::sync::Arc::<str>::from(name);
            for site in &mut self.sites[first..] {
                site.2 = Some(name.clone());
            }
        }
    }

    pub(in crate::slide_order) fn redirect(
        &mut self,
        source: &document_structure::Snapshot,
        kept: &std::collections::HashSet<u32>,
        pending: &mut SlideRemovals,
        item: usize,
        warnings: &mut Vec<String>,
    ) {
        if self.sites.is_empty() {
            return;
        }
        // A selection can contain consecutive slides. Walk backwards once
        // so they all use the same first surviving successor.
        let slides = source.slides();
        let mut successors = vec![None; slides.len()];
        let mut next = None;
        let mut number = slides
            .iter()
            .filter(|s| kept.contains(&s.persist_id()))
            .count();
        let mut places = HashMap::new();
        for (i, slide) in slides.iter().enumerate().rev() {
            places.insert(slide.persist_id(), i + 1);
            successors[i] = next;
            if kept.contains(&slide.persist_id()) {
                next = Some((slide.slide_id(), number));
                number -= 1;
            }
        }
        self.sites.sort_unstable_by_key(|s| (s.0, s.1));
        self.sites.dedup();
        for (id, owner, name) in self.sites.drain(..) {
            let Some(Change::Removed(position, _)) = self.links.get(&id) else {
                continue;
            };
            let action = if successors[position.get()].is_some() {
                "Redirected"
            } else {
                "Disabled"
            };
            let place = match places.get(&owner) {
                Some(number) => format!("slide {number}"),
                None => format!("page with persist ID {owner}"),
            };
            let name = name.unwrap_or_else(|| format!("hyperlink {id}").into());
            warnings.push(format!(
                "{action} jump from {name:?} on {place} after removing slide {}.",
                position.get() + 1
            ));
        }
        for (&id, change) in &mut self.links {
            if let Change::Removed(position, _) = *change
                && self.owners.contains_key(&id)
            {
                let (slide, number) = successors[position.get()].unwrap_or_else(|| {
                    // Keep the deleted ID reserved and prevent an ordinal
                    // fallback from reactivating the link after an append.
                    pending.links.insert(id, (item, position));
                    (slides[position.get()].slide_id(), 0)
                });
                *change = Change::Moved(slide, number);
            }
        }
    }
}

pub(in crate::slide_order) fn warn_shows(
    doc: &document_structure::Snapshot,
    changes: &[StructuralChange],
    warnings: &mut Vec<String>,
) -> Result<()> {
    if !doc
        .record()
        .children
        .iter()
        .any(|r| r.record_type == T::NamedShows)
    {
        return Ok(());
    }
    let mut removed = HashMap::new();
    for change in changes {
        if let StructuralChange::Remove(slide) = change {
            let id = read_payload_u32(&slide.payload.group[0].data, 12)?;
            removed.insert(id, slide.position.get() + 1);
        }
    }
    show_lists(doc.bytes(), &mut |show, atom| {
        let mut seen = std::collections::HashSet::new();
        for id in wire::payload(atom)?.as_chunks::<4>().0 {
            let id = u32::from_le_bytes(*id);
            if let Some(n) = removed.get(&id)
                && seen.insert(id)
            {
                let name = children_of(show, T::CString)
                    .next()
                    .and_then(|s| crate::text_edit::decode_utf16(&s[8..]).ok())
                    .filter(|s| !s.is_empty())
                    .unwrap_or_else(|| "unnamed show".into());
                warnings.push(format!("Removed slide {n} from custom show {name:?}."));
            }
        }
        Ok(None)
    })?;
    Ok(())
}
