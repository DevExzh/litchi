//! Publish one history step for a group of slides in a PPT dump.
use super::{Edit, File, Result, SemanticLimits, wrap_ppt};
use crate::batch::BatchItem;

impl Edit {
    pub(crate) fn append_ppt_slides(&mut self, items: &[BatchItem<'_>]) -> Result<Option<usize>> {
        let File::Ppt(base) = &self.current else {
            return Ok(None);
        };
        if self.limits != SemanticLimits::default()
            || items.len() > self.limits.max_operations().saturating_sub(self.operations)
        {
            return Ok(None);
        }
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let Some((commit, start)) = crate::format::ppt::write::add_slide::append(
            base,
            items,
            &self.limits.with_snapshot_budget(budget),
        ) else {
            return Ok(None);
        };
        let (step, ()) = wrap_ppt(base, commit, ())?;
        self.admit_published(step, Vec::new())?;
        self.operations += items.len();
        Ok(Some(start))
    }
}
