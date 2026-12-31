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
        let changed = match (&mut self.pending, &self.current) {
            (super::RunState::XlsCells(run), File::Xls(_)) => {
                let plan = run.cell_plan(&target, props, &self.limits).ok()??;
                run.stage_input(plan, index)?
            },
            (super::RunState::Idle, File::Xls(file)) => {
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

    // Once the isolated group passes full admission, its semantic patch
    // and intermediate images can go. Undo already shares the original
    // and latest files. Nothing remains for ReadHistory to deduct later.
    pub(crate) fn finish_xls_inputs(&mut self, history: &mut super::ReadHistory) {
        use super::Leaf;
        let Some(step) = &mut self.steps.last else {
            return;
        };
        let (first, last) = match &step.leaf {
            Leaf::Ends(pair) => (&pair.0, &pair.1),
            leaf => (leaf, leaf),
        };
        let original = match first {
            Leaf::Xls(patch) => patch.before().len(),
            Leaf::XlsInputs(bytes) => *bytes,
            _ => return,
        };
        let Leaf::Xls(patch) = last else {
            return;
        };
        step.snapshot_bytes = original.saturating_add(patch.after().len());
        step.leaf = Leaf::XlsInputs(original);
        self.snapshot_bytes = step.snapshot_bytes;
        *history = super::ReadHistory::default();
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
