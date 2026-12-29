//! A run of ODS additions retains one reversible pair of snapshots.
use super::{Edit, File, Path, Result, pending, wrap_ods};
use crate::path::PathArg;

impl Edit {
    pub(crate) fn insert_ods(
        &mut self,
        parent: &PathArg<'_>,
        positions: &[Option<usize>],
        features: &[crate::BatchItem<'_>],
    ) -> Result<Vec<Path<'static>>> {
        let File::Ods(file) = &self.current else {
            return Err(pending());
        };
        let count = positions.len() + features.len();
        if count > self.limits.max_operations().saturating_sub(self.operations) {
            return Err(pending());
        }
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let limits = self.limits.with_snapshot_budget(budget);
        let (commit, paths) = if features.is_empty() {
            file.insert_rows(parent, positions, &limits)?
        } else if features[0]
            .kind
            .as_deref()
            .is_some_and(|k| k.eq_ignore_ascii_case("picture"))
        {
            file.insert_pictures(parent, features, &limits)?
        } else {
            file.insert_conditions(parent, features, &limits)?
        };
        let (step, ()) = wrap_ods(file, commit, ())?;
        self.admit_published(step, Vec::new())?;
        self.operations += count;
        Ok(paths)
    }
}
