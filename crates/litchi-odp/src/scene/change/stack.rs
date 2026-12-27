//! Splices of page objects and group members.
use super::{
    Fragment, Object, ObjectRef, Planner, Result, Scope, invalid, missing, referenced, unsupported,
};
impl<'a> Planner<'a> {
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
        let at = if to > from {
            objects[to].range.end
        } else {
            objects[to].range.start
        };
        self.push(object.range.clone(), Fragment::Delete);
        self.push(at..at, Fragment::Relocated(object.range.clone()));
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
        let left = self.object(first)?.range.clone();
        let right = self.object(second)?.range.clone();
        self.push(left.clone(), Fragment::Relocated(right.clone()));
        self.push(right, Fragment::Relocated(left));
        Ok(())
    }
}
