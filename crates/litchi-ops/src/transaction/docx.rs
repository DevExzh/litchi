//! Publish consecutive DOCX changes together.
use std::collections::HashMap;

use super::{Edit, File, Path, Result, SemanticLimits, docx_step};
use crate::format::docx::{Docx, ListAdd, write::Commit};

/// The paths of the new elements, and the new identifiers of the instances
/// whose own were in use.
pub(crate) type AddedLists = (Vec<Path<'static>>, HashMap<i64, i64>);

impl Edit {
    /// Apply overrides while the source still occupies its original position.
    /// Both native commits share one wire operation and one rollback boundary.
    pub(crate) fn move_docx(
        &mut self,
        path: crate::PathArg<'_>,
        to: crate::Placement<'_>,
        props: &crate::Props<'_>,
    ) -> Result<()> {
        use crate::IntoTarget as _;
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let limits = self.limits.with_snapshot_budget(budget);
        self.execute_steps(|file| {
            let File::Docx(base) = file else {
                return Err(super::pending());
            };
            base.check_move_props(&path, props)?;
            let set =
                base.set_command_with_limits(&path.clone().into_target()?, props, &limits, None)?;
            let first = docx_step(base, set, false);
            let File::Docx(updated) = &first.after else {
                return Err(super::pending());
            };
            let limits = limits.with_snapshot_budget(budget.saturating_sub(first.snapshot_bytes));
            let moved = updated.move_to_with_limits(path, to, &limits)?;
            let second = docx_step(updated, moved, false);
            Ok((vec![first, second], ()))
        })
    }

    pub(crate) fn remove_docx(
        &mut self,
        target: crate::TargetArg<'_>,
        props: &crate::Props<'_>,
    ) -> Result<()> {
        self.admit_docx_operation()?;
        self.flush_pending()?;
        let limits = self.limits.with_snapshot_budget(
            self.limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes),
        );
        self.execute(|file| {
            let File::Docx(handle) = file else {
                return Err(super::pending());
            };
            super::wrap(handle, handle.remove_tracked(target, props, &limits)?, ())
        })
    }

    /// `None` when the commands go to the ordinary writer one by one.
    pub(crate) fn docx_lists(&mut self, items: &[ListAdd<'_>]) -> Result<Option<AddedLists>> {
        self.docx_group(items.len(), false, |base, budget| {
            let added = base.add_lists(items, budget)?;
            Some((added.commit, (added.paths, added.renamed)))
        })
    }

    pub(crate) fn docx_group<T>(
        &mut self,
        count: usize,
        inserts: bool,
        write: impl FnOnce(&Docx, usize) -> Option<(Commit, T)>,
    ) -> Result<Option<T>> {
        self.flush_pending()?;
        let File::Docx(base) = &self.current else {
            return Ok(None);
        };
        if self.limits != SemanticLimits::default()
            || count > self.limits.max_operations().saturating_sub(self.operations)
        {
            return Ok(None);
        }
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let Some((commit, results)) = write(base, budget) else {
            return Ok(None);
        };
        let step = docx_step(base, commit, inserts && self.snapshot_bytes > 0);
        if step.snapshot_bytes > budget {
            return Ok(None);
        }
        self.admit_published(step, Vec::new())?;
        self.operations += count;
        Ok(Some(results))
    }

    /// A selector may include editable boxes as well as one whose text
    /// cannot change. Resolve the entire selection before retrying it.
    pub(crate) fn retry_box_text(
        &mut self,
        item: &crate::BatchItem<'_>,
    ) -> Result<Option<(Vec<crate::Error>, bool)>> {
        let (File::Docx(base), Some(path), Some(props)) =
            (&self.current, item.path.as_deref(), item.props.as_ref())
        else {
            return Ok(None);
        };
        let target = crate::TargetArg::parse(path)?;
        if !target.is_selector() {
            return Ok(None);
        }
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let mut warnings = Vec::new();
        let Some(commit) = base.retry_box_text(&target, props, budget, &mut warnings)? else {
            return Ok(None);
        };
        let step = docx_step(base, commit, false);
        self.isolated(|edit| edit.execute(|_| Ok((step, warnings))))
            .map(Some)
    }
}

impl Edit {
    /// Publish a group of inserted DOCX parts as one reversible change.
    pub(crate) fn docx_stories(
        &mut self,
        props: &crate::Props<'_>,
        lists: &HashMap<i64, i64>,
        prefix: Option<usize>,
    ) -> Result<Vec<crate::Error>> {
        self.admit_docx_operation()?;
        let File::Docx(base) = &self.current else {
            return Err(super::pending());
        };
        let (commit, warnings) = base.import_stories(props, lists, prefix)?;
        let mut step = docx_step(base, commit, false);
        for (key, value) in props.iter() {
            step.snapshot_bytes = step
                .snapshot_bytes
                .saturating_add(key.as_str().len() + value.as_text().map_or(0, str::len));
        }
        self.admit_published(step, Vec::new())?;
        self.operations += 1;
        Ok(warnings)
    }
}
