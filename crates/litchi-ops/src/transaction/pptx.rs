//! Publish direct shape commands together up to the first refusal.
use super::{Edit, File, Path, Result, SemanticLimits, wrap_pptx};
use crate::batch::BatchItem;

impl Edit {
    pub(crate) fn starts_pptx_shapes(&self, item: &BatchItem<'_>) -> bool {
        matches!(&self.current, File::Pptx(base) if base.starts_shape_group(item, &self.limits))
    }

    pub(crate) fn pptx_shapes(
        &mut self,
        ops: &[BatchItem<'_>],
    ) -> Result<Option<Vec<Option<Box<Path<'static>>>>>> {
        self.flush_pending()?;
        let File::Pptx(base) = &self.current else {
            return Ok(None);
        };
        if self.limits != SemanticLimits::default()
            || ops.len() > self.limits.max_expanded_targets()
            || ops.len() > self.limits.max_operations().saturating_sub(self.operations)
        {
            return Ok(None);
        }
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let Some((commit, paths)) =
            base.direct_shapes(ops, &self.limits.with_snapshot_budget(budget))
        else {
            return Ok(None);
        };
        if commit.snapshot_bytes() > budget {
            return Ok(None);
        }
        let (step, paths) = wrap_pptx(base, commit, paths)?;
        self.admit_published(step, Vec::new())?;
        self.operations += paths.len();
        Ok(Some(paths))
    }
}
