//! Publish one history step for consecutive slides of a PPT batch.
use super::{Edit, File, Result, SemanticLimits, wrap_ppt};
use crate::batch::BatchItem;
use crate::format::ppt::write::add_slide::{Refused, append};

impl Edit {
    pub(crate) fn append_ppt_slides(
        &mut self,
        items: &[BatchItem<'_>],
    ) -> Result<std::result::Result<usize, Refused>> {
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
        let (commit, start) = match append(base, items, &self.limits.with_snapshot_budget(budget)) {
            Ok(done) => done,
            Err(refused) => return Ok(Err(refused)),
        };
        let (step, ()) = wrap_ppt(base, commit, ())?;
        self.admit_published(step, Vec::new())?;
        self.operations += items.len();
        Ok(Ok(start))
    }

    /// Whether one step may stand for many slides. A caller with limits of
    /// its own has each slide counted against them.
    pub(crate) fn groups_ppt_slides(&self) -> bool {
        self.limits == SemanticLimits::default() && matches!(self.current, File::Ppt(_))
    }
}
