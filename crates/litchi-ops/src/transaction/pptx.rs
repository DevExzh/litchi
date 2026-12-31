//! Publish direct shape commands together up to the first refusal.
use super::{
    Edit, Error, File, LimitKind, Path, Result, RunState, SemanticLimits, pending, wrap_pptx,
};
use crate::batch::BatchItem;
use crate::format::pptx::write::coalesce::Plan;

impl Edit {
    pub(crate) fn independent_shape_refusal(
        &self,
        op: &crate::batch::BatchOp<'_>,
    ) -> Option<crate::Error> {
        let File::Pptx(base) = &self.current else {
            return None;
        };
        base.independent_shape_refusal(op, &self.limits)
    }

    pub(crate) fn missing_pptx_removals(
        &self,
        items: &[BatchItem<'_>],
        report: &mut dyn FnMut(crate::Error),
    ) {
        if let File::Pptx(base) = &self.current {
            base.missing_removals(items, report);
        }
    }

    pub(crate) fn starts_pptx_shapes(&self, item: &BatchItem<'_>) -> bool {
        matches!(&self.current, File::Pptx(base) if base.starts_shape_group(item, &self.limits))
    }

    pub(crate) fn pptx_remove_slides(
        &mut self,
        positions: &[usize],
    ) -> Result<Option<Vec<Vec<String>>>> {
        self.flush_pending()?;
        let File::Pptx(base) = &self.current else {
            return Ok(None);
        };
        if self.limits != SemanticLimits::default()
            || positions.len() > self.limits.max_expanded_targets()
            || positions.len() > self.limits.max_operations().saturating_sub(self.operations)
        {
            return Ok(None);
        }
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let Some((commit, warnings)) =
            base.remove_linked_slides(positions, &self.limits.with_snapshot_budget(budget))
        else {
            return Ok(None);
        };
        if commit.snapshot_bytes() > budget {
            return Ok(None);
        }
        let (step, ()) = wrap_pptx(base, commit, ())?;
        self.admit_published(step, Vec::new())?;
        self.operations += positions.len();
        Ok(Some(warnings))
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

    pub(crate) fn plan_pptx(
        &mut self,
        target: &crate::TargetArg<'_>,
        props: &crate::Props<'_>,
    ) -> Result<Option<Plan>> {
        let File::Pptx(handle) = &self.current else {
            return Err(pending());
        };
        match &mut self.pending {
            RunState::PptxShapes(run) => run.shape_plan(target, props, &self.limits),
            _ => handle.shape_plan(target, props, &self.limits),
        }
    }

    pub(crate) fn stage_pptx(
        &mut self,
        mut plan: Plan,
        target: &crate::TargetArg<'_>,
        props: &crate::Props<'_>,
        index: usize,
    ) -> Result<Option<bool>> {
        if self.operations >= self.limits.max_operations() {
            return Err(Error::Limit {
                kind: LimitKind::Operations,
                observed: self.operations.checked_add(1).unwrap_or(usize::MAX),
                maximum: self.limits.max_operations(),
            }
            .into());
        }
        if matches!(
            &self.pending,
            RunState::PptxShapes(run) if run.requires_barrier(&plan, &self.limits)
        ) {
            self.flush_pending()?;
            // A repeated shape may merge partial geometry with earlier
            // assignments. Resolve it again against the published run.
            let File::Pptx(handle) = &self.current else {
                return Err(pending());
            };
            let Some(replanned) = handle.shape_plan(target, props, &self.limits)? else {
                return Ok(None);
            };
            plan = replanned;
        }
        let changed = match &mut self.pending {
            RunState::PptxShapes(run) => run.stage(plan, index)?,
            _ => {
                let File::Pptx(handle) = &self.current else {
                    return Err(pending());
                };
                let mut run = crate::format::pptx::write::coalesce::Run::new(
                    handle,
                    &self.limits,
                    self.limits
                        .max_snapshot_bytes()
                        .saturating_sub(self.snapshot_bytes),
                )?;
                let staged = run.stage(plan, index);
                self.begin(RunState::PptxShapes(run))?;
                staged?
            },
        };
        self.operations += 1;
        Ok(Some(changed))
    }
}
