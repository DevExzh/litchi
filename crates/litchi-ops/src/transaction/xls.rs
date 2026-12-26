//! Publish inserted rows and their layout as one reversible XLS batch step.

use super::{Edit, File, Path, Result, pending, wrap_xls};
use crate::BatchItem;

impl Edit {
    pub(crate) fn insert_xls_rows(
        &mut self,
        items: &[BatchItem<'_>],
        split: &mut usize,
    ) -> Result<Vec<Path<'static>>> {
        let File::Xls(file) = &self.current else {
            return Err(pending());
        };
        if items.len() > self.limits.max_operations().saturating_sub(self.operations) {
            return Err(pending());
        }
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let (commit, paths) =
            file.insert_row_run(items, &self.limits.with_snapshot_budget(budget), split)?;
        let (step, ()) = wrap_xls(file, commit, ())?;
        self.admit_published(step, Vec::new())?;
        self.operations += items.len();
        Ok(paths)
    }
}
