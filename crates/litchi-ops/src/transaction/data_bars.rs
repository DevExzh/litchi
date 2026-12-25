//! Consecutive data-bar commands of a workbook share a single native edit.
use super::steps::{Leaf, Step};
use super::{Edit, Error, LimitKind, RunState, pending, wrap_xlsx};
use crate::{File, Result, format::xlsx::data_bars::Run};

impl Edit {
    pub(super) fn data_bars(&mut self, first: usize) -> Result<&mut Run> {
        self.check()?;
        if self.operations >= self.limits.max_operations() {
            self.flush_pending()?;
            return Err(Error::Limit {
                kind: LimitKind::Operations,
                observed: self.operations.saturating_add(1),
                maximum: self.limits.max_operations(),
            }
            .into());
        }
        if !matches!(self.pending, RunState::DataBars(..)) {
            self.flush_pending()?;
            let File::Xlsx(handle) = &self.current else {
                return Err(pending());
            };
            let extends = self.steps.last.is_some();
            let spent = if extends { 0 } else { self.snapshot_bytes };
            let budget = self.limits.max_snapshot_bytes().saturating_sub(spent);
            let run = Run::new(handle, self.limits.with_snapshot_budget(budget), first)?;
            self.begin(RunState::DataBars(Box::new(run), extends))?;
        }
        match &mut self.pending {
            RunState::DataBars(run, _) => Ok(run),
            _ => Err(pending()),
        }
    }
}

/// Publish the bars. The history holds only the first and the last workbook
/// of a transaction, so bars that extend an earlier step replace its result
/// and cost what they add to the workbook, not another pair of images.
pub(super) fn publish(run: Run, extends: bool) -> Result<(Step, ())> {
    let (base, commit) = run.commit()?;
    let (mut step, ()) = wrap_xlsx(&base, commit, ())?;
    if extends && let Leaf::Xlsx(ends) = &step.leaf {
        let before = ends.source.retained_bytes();
        step.snapshot_bytes = ends.target.retained_bytes().saturating_sub(before);
    }
    Ok((step, ()))
}
