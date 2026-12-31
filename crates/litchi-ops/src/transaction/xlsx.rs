//! Publish a complete worksheet run or leave the current snapshot unchanged.

use super::{Edit, wrap_xlsx};
use crate::format::xlsx::{BatchStage, Outcomes};
use crate::{BatchItem, File};

impl Edit {
    pub(crate) fn xlsx_sort_batch(&mut self, active: bool) {
        if let File::Xlsx(file) = &mut self.current {
            *file = file.sort_batch(active);
        }
    }

    #[cfg(feature = "eval")]
    pub(crate) fn array_cache_budget(&mut self, bytes: usize) {
        self.limits.array_cache_bytes = bytes;
    }

    pub(crate) fn import_xlsx_cells(
        &mut self,
        path: crate::path::PathArg<'_>,
        props: &crate::Props<'_>,
    ) -> crate::Result<()> {
        self.flush_pending()?;
        let limits = self.limits.with_snapshot_budget(
            self.limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes),
        );
        self.execute(|file| {
            let File::Xlsx(handle) = file else {
                return Err(super::pending());
            };
            wrap_xlsx(handle, handle.import_cells(&path, props, &limits)?, ())
        })
    }

    pub(crate) fn shift_cells(
        &mut self,
        path: crate::path::PathArg<'_>,
        up: bool,
    ) -> crate::Result<()> {
        // The batch dispatcher has checked the operation limit and isolated
        // this command, including flushing earlier pending edits.
        let limits = self.limits.with_snapshot_budget(
            self.limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes),
        );
        let File::Xlsx(handle) = &self.current else {
            return Err(super::pending());
        };
        let (step, ()) = wrap_xlsx(handle, handle.shift_cells(path, up, &limits)?, ())?;
        self.admit_published(step, Vec::new())?;
        self.operations += 1;
        Ok(())
    }

    /// Returns how many items fit when the group is refused, and whether the
    /// item after them is refused for certain.
    ///
    /// A staging refusal gives the precise boundary. Only a failure at
    /// publication needs probes. Discard every probe, so no partial result
    /// can split a successful run of scalar cells into smaller history steps.
    pub(crate) fn xlsx_group(
        &mut self,
        items: &[BatchItem<'_>],
        stage: BatchStage,
    ) -> Result<Outcomes, (usize, bool)> {
        let mut at = 0;
        if let Some(results) = self.stage_xlsx_group(items, stage, &mut at) {
            return Ok(results);
        }
        if at < items.len() {
            return Err((at, true));
        }
        let (mut good, mut bad) = (0, items.len());
        while bad - good > 1 {
            let mid = good + (bad - good) / 2;
            let saved = self.savepoint();
            let valid = self
                .stage_xlsx_group(&items[..mid], stage, &mut at)
                .is_some();
            self.rollback_to(saved);
            if valid {
                good = mid;
            } else {
                bad = mid;
            }
        }
        Err((good, false))
    }

    fn stage_xlsx_group(
        &mut self,
        items: &[BatchItem<'_>],
        stage: BatchStage,
        at: &mut usize,
    ) -> Option<Outcomes> {
        let File::Xlsx(file) = &self.current else {
            return None;
        };
        if file.signature() == crate::format::signature::Signature::Signed
            || items.len() > self.limits.max_operations().saturating_sub(self.operations)
        {
            return None;
        }
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let (commit, mut results, cells) =
            stage(file, items, &self.limits.with_snapshot_budget(budget), at)?;
        let (step, ()) = wrap_xlsx(file, commit, ()).ok()?;
        let (results, _) = self
            .isolated(|edit| {
                edit.admit_published(step, Vec::new())?;
                edit.operations += results.len() - cells.len();
                for i in cells {
                    *at = i;
                    let item = &items[i];
                    let path = item.path.as_deref().ok_or_else(super::pending)?;
                    let props = item.props.as_ref().ok_or_else(super::pending)?;
                    results[i].0 = edit
                        .coalesce_set(path, props, i)?
                        .ok_or_else(super::pending)?;
                }
                *at = items.len();
                Ok(results)
            })
            .ok()?;
        Some(results)
    }
}
