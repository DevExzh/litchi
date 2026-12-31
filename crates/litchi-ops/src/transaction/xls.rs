//! Publish related XLS changes in one reversible batch step.

use super::{Edit, File, Path, Result, pending, wrap_xls};
use crate::BatchItem;

impl Edit {
    // A declined item stays on the stream. Repeated coordinates must end
    // the attempt before the atomic coalescer can publish the earlier run.
    pub(crate) fn stage_xls_input(
        &mut self,
        path: &str,
        props: &crate::Props<'_>,
        index: usize,
    ) -> Option<bool> {
        use crate::format::xls::write::coalesce::Run;
        let target = crate::TargetArg::parse(path).ok()?;
        if self.operations >= self.limits.max_operations() {
            return None;
        }
        let changed = match &mut self.pending {
            super::RunState::XlsCells(run) => {
                let plan = run.cell_plan(&target, props, &self.limits).ok()??;
                run.stage_input(plan, index)?
            },
            super::RunState::Idle => {
                let File::Xls(file) = &self.current else {
                    return None;
                };
                if file.signature() != crate::format::signature::Signature::Unsigned {
                    return None;
                }
                let plan = file.cell_plan(&target, props, &self.limits).ok()??;
                if !plan.stored_scalar() {
                    return None;
                }
                let budget = self
                    .limits
                    .max_snapshot_bytes()
                    .saturating_sub(self.snapshot_bytes);
                let mut run = Run::new(file, &self.limits, budget).ok()?;
                let changed = run.stage_input(plan, index)?;
                self.begin(super::RunState::XlsCells(run)).ok()?;
                changed
            },
            _ => return None,
        };
        self.operations += 1;
        Some(changed)
    }

    // The next command needs the same history headroom it would have
    // after individual sets. Keep the exact comparison, releasing the
    // group's semantic operations only after the full patch passed admission.
    pub(crate) fn finish_xls_inputs(&mut self) -> Result<()> {
        use crate::format::xls::write::StepPatch;
        self.flush_pending()?;
        let Some(step) = &mut self.steps.last else {
            return Ok(());
        };
        let super::Leaf::Xls(patch) = &mut step.leaf else {
            return Err(pending());
        };
        let bytes = patch.before().len() + patch.after().len();
        let released = step.snapshot_bytes.checked_sub(bytes).ok_or_else(pending)?;
        **patch = StepPatch::Inputs(patch.before().into(), patch.after().into());
        step.snapshot_bytes = bytes;
        self.snapshot_bytes -= released;
        Ok(())
    }

    pub(crate) fn shift_xls_cells(
        &mut self,
        path: crate::path::PathArg<'_>,
        up: bool,
        key: &str,
    ) -> Result<()> {
        self.flush_pending()?;
        let File::Xls(file) = &self.current else {
            return Err(pending());
        };
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let commit =
            file.remove_shifted(path, up, key, &self.limits.with_snapshot_budget(budget))?;
        let (step, ()) = wrap_xls(file, commit, ())?;
        self.admit_published(step, Vec::new())?;
        self.operations += 1;
        Ok(())
    }

    pub(crate) fn insert_xls_rows(
        &mut self,
        items: &[BatchItem<'_>],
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
            file.insert_row_run(items, &self.limits.with_snapshot_budget(budget))?;
        let (step, ()) = wrap_xls(file, commit, ())?;
        self.admit_published(step, Vec::new())?;
        self.operations += items.len();
        Ok(paths)
    }
}
