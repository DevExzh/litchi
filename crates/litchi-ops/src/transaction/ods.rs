//! A run of ODS row insertions retains one reversible pair of snapshots.
use super::{Edit, File, Path, Result, pending, wrap_ods};
use crate::path::PathArg;

impl Edit {
    pub(crate) fn insert_ods_rows(
        &mut self,
        parent: &PathArg<'_>,
        positions: &[Option<usize>],
    ) -> Result<Vec<Path<'static>>> {
        let File::Ods(file) = &self.current else {
            return Err(pending());
        };
        if positions.len() > self.limits.max_operations().saturating_sub(self.operations) {
            return Err(pending());
        }
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let (commit, paths) =
            file.insert_rows(parent, positions, &self.limits.with_snapshot_budget(budget))?;
        let (step, ()) = wrap_ods(file, commit, ())?;
        self.admit_published(step, Vec::new())?;
        self.operations += positions.len();
        Ok(paths)
    }
}
