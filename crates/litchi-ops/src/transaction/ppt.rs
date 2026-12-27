//! Publish one history step for consecutive appends of a PPT batch.
use super::{Edit, File, Result, SemanticLimits, wrap_ppt};
use crate::batch::BatchItem;
use crate::format::ppt::write::{add_shape, add_slide, slide_path};
use crate::path::Path;
use add_slide::{Append, Refused};

impl Edit {
    /// Append the items of a group and return their paths.
    pub(crate) fn append_ppt(
        &mut self,
        append: Append,
        items: &[BatchItem<'_>],
    ) -> Result<std::result::Result<Vec<Path<'static>>, Refused>> {
        let File::Ppt(base) = &self.current else {
            return Ok(Err(Refused::Group));
        };
        if items.len() > self.limits.max_operations().saturating_sub(self.operations) {
            return Ok(Err(Refused::Group));
        }
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let limits = self.limits.with_snapshot_budget(budget);
        let added = match append {
            Append::Slides => add_slide::append(base, items, &limits).map(|(commit, start)| {
                let paths = (start..start + items.len()).map(slide_path).collect();
                (commit, paths)
            }),
            Append::Drawings => add_shape::append(base, items, &limits),
        };
        let (commit, paths) = match added {
            Ok(done) => done,
            Err(refused) => return Ok(Err(refused)),
        };
        let (step, ()) = wrap_ppt(base, commit, ())?;
        self.admit_published(step, Vec::new())?;
        self.operations += items.len();
        Ok(Ok(paths))
    }

    /// Whether one step may stand for many items. A caller with limits of
    /// its own has each item counted against them.
    pub(crate) fn groups_ppt(&self) -> bool {
        self.limits == SemanticLimits::default() && matches!(self.current, File::Ppt(_))
    }
}

impl Edit {
    /// Resolve each selector on its own input while delaying the shared
    /// destination check until all items have run.
    pub(crate) fn remove_ppt(
        &mut self,
        target: crate::TargetArg<'_>,
        index: usize,
    ) -> Result<bool> {
        let limits = self.limits.with_snapshot_budget(
            self.limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes),
        );
        let mut removals = self.ppt_removals.take().unwrap_or_default();
        let result = self.isolated(|edit| {
            edit.execute(|file| {
                let File::Ppt(base) = file else {
                    unreachable!()
                };
                let commit = base.remove_in_batch(target, &limits, Some((&mut removals, index)))?;
                wrap_ppt(base, commit, ())
            })
        });
        self.ppt_removals = Some(removals);
        result.map(|(_, changed)| changed)
    }

    pub(crate) fn advance_ppt_removals(&mut self) -> Result<()> {
        if let Some(removals) = &mut self.ppt_removals
            && !removals.is_empty()
            && let File::Ppt(file) = &self.current
        {
            removals.advance(file.reader()?)?;
        }
        Ok(())
    }

    pub(crate) fn check_ppt_removals(&mut self) -> Result<()> {
        if let Some(removals) = self.ppt_removals.take()
            && !removals.is_empty()
            && let File::Ppt(file) = &self.current
        {
            removals
                .check(file.reader()?)
                .map_err(|(index, e)| crate::Error::from(e).with_item(index))?;
        }
        Ok(())
    }
}
