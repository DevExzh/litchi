//! Consecutive direct data-bar commands share a single worksheet owner.
use super::{Edit, Error, LimitKind, RunState, pending};
use crate::{File, Result, format::xlsx::data_bars::Run};

impl Edit {
    pub(super) fn data_bars(&mut self, sheet: usize, first: usize) -> Result<&mut Run> {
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
        if !matches!(&self.pending, RunState::DataBars(run) if run.sheet==sheet) {
            self.flush_pending()?;
            let File::Xlsx(handle) = &self.current else {
                return Err(pending());
            };
            let budget = self
                .limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes);
            let run = Run::new(
                handle,
                sheet,
                self.limits.with_snapshot_budget(budget),
                first,
            )?;
            self.begin(RunState::DataBars(Box::new(run)));
        }
        match &mut self.pending {
            RunState::DataBars(run) => Ok(run),
            _ => Err(pending()),
        }
    }
}
