//! Splices of page objects and group members.
use super::{
    Fragment, Object, ObjectRef, Planner, Result, Scope, invalid, missing, referenced, unsupported,
};
impl super::Scene {
    /// Whether stacking edits may safely relocate and renumber a sibling list.
    /// An opaque link must not prevent an unrelated native splice.
    #[doc(hidden)]
    pub fn can_reorder(&self, xml: &str, objects: &[Object]) -> bool {
        self.prefixes.draw.is_some() && objects.iter().all(|o| o.drawing_range(xml).is_some())
    }
}

impl<'a> Planner<'a> {
    // The two splice ranges must have the same boundary convention. If
    // the list was unsafe to normalize, keep the original native slots
    // for both the source and its anchor, including on a swap.
    fn pair(
        &self,
        objects: &[Object],
        a: &Object,
        b: &Object,
    ) -> (std::ops::Range<usize>, std::ops::Range<usize>) {
        if self.scene.can_reorder(self.xml, objects)
            && let (Some(left), Some(right)) =
                (a.drawing_range(self.xml), b.drawing_range(self.xml))
        {
            (left, right)
        } else {
            (a.range(), b.range())
        }
    }

    pub(super) fn reorder(&mut self, source: &[Object], order: &[usize]) -> Result<()> {
        let mut used = vec![false; source.len()];
        if source.len() != order.len() {
            return Err(invalid("incomplete slide stacking order"));
        }
        let range = |object: &Object| {
            object
                .page_link
                .as_ref()
                .map(|link| link.bytes.clone())
                .or_else(|| object.drawing_range(self.xml))
                .ok_or_else(|| unsupported("cannot move part of a drawing link"))
        };
        // A link can cover several drawing positions but occupies just
        // one XML slot. Keep its children together in their original order.
        let mut slots = source.iter().enumerate().filter(|(i, object)| {
            object
                .page_link
                .as_ref()
                .is_none_or(|link| *i == link.members.start)
        });
        let mut edits = Vec::new();
        for (i, &j) in order.iter().enumerate() {
            if j >= source.len() || std::mem::replace(&mut used[j], true) {
                return Err(invalid("invalid slide stacking order"));
            }
            if let Some(members) = source[j].shared_link_members() {
                if j != members.start {
                    continue;
                }
                if !order[i..].iter().copied().take(members.len()).eq(members) {
                    return Err(unsupported(
                        "choose a position before or after the drawings that share a link",
                    ));
                }
            }
            let (slot, old) = slots
                .next()
                .ok_or_else(|| invalid("invalid slide stacking order"))?;
            if slot != j {
                edits.push((range(old)?, Fragment::Relocated(range(&source[j])?)));
            }
        }
        self.edits.extend(edits);
        Ok(())
    }

    fn objects(&self, reference: &ObjectRef) -> Result<&'a [Object]> {
        let page = self.page(reference.page)?;
        let mut objects = match reference.scope {
            Scope::Page => page.objects.as_slice(),
            Scope::Notes => {
                &page
                    .notes
                    .as_ref()
                    .ok_or_else(|| missing("notes page"))?
                    .objects
            },
        };
        let Some((_, parents)) = reference.path.split_last() else {
            return Err(missing("object"));
        };
        for &index in parents {
            objects = &objects.get(index).ok_or_else(|| missing("group"))?.children;
        }
        Ok(objects)
    }

    pub(super) fn remove_object(&mut self, reference: &ObjectRef) -> Result<()> {
        if reference.scope == Scope::Notes {
            return Err(unsupported("ODP notes-page objects cannot be removed"));
        }
        let object = self.object(reference)?;
        if let Some(id) = &object.id
            && (referenced(self.xml, id, &object.start_tag)
                || self.connected(&self.page(reference.page)?.objects, id))
        {
            return Err(unsupported(
                "the ODP object is referenced by an animation or another object",
            ));
        }
        self.push(object.range.clone(), Fragment::Delete);
        Ok(())
    }

    pub(super) fn move_object(&mut self, reference: &ObjectRef, to: usize) -> Result<()> {
        let objects = self.objects(reference)?;
        let from = *reference.path.last().ok_or_else(|| missing("object"))?;
        let object = objects.get(from).ok_or_else(|| missing("object"))?;
        if to >= objects.len() {
            return Err(invalid("the ODP object position is outside the page"));
        }
        if to == from {
            return Ok(());
        }
        let (moved, anchor) = self.pair(objects, object, &objects[to]);
        if (object.wrapped && moved == object.range())
            || (objects[to].wrapped && anchor == objects[to].range())
        {
            return Err(unsupported("cannot move part of a drawing link"));
        }
        let at = if to > from { anchor.end } else { anchor.start };
        self.push(moved.clone(), Fragment::Delete);
        self.push(at..at, Fragment::Relocated(moved));
        Ok(())
    }

    pub(super) fn swap_objects(&mut self, first: &ObjectRef, second: &ObjectRef) -> Result<()> {
        if first.page != second.page
            || first.scope != second.scope
            || first.path.len() != second.path.len()
            || first.path[..first.path.len() - 1] != second.path[..second.path.len() - 1]
        {
            return Err(unsupported(
                "ODP objects can be exchanged within one list only",
            ));
        }
        if first == second {
            return Ok(());
        }
        let a = self.object(first)?;
        let b = self.object(second)?;
        if a.shared_link_members() != b.shared_link_members() {
            return Err(unsupported("cannot exchange drawings across a shared link"));
        }
        let (left, right) = self.pair(self.objects(first)?, a, b);
        // Inside one shared link the drawings change places on their own.
        // Any other link has to travel with its drawing.
        if a.shared_link_members().is_none()
            && ((a.wrapped && left == a.range()) || (b.wrapped && right == b.range()))
        {
            return Err(unsupported("cannot move part of a drawing link"));
        }
        self.push(left.clone(), Fragment::Relocated(right.clone()));
        self.push(right, Fragment::Relocated(left));
        Ok(())
    }
}
