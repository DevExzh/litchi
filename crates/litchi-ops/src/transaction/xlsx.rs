//! Publish a complete worksheet run or leave the current snapshot unchanged.

use super::{Edit, SemanticLimits, wrap_xlsx};
use crate::format::xlsx::{BatchWrite, Outcomes, Xlsx};
use crate::{BatchItem, File};

impl Edit {
    pub(crate) fn xlsx_group(
        &mut self,
        items: &[BatchItem<'_>],
        stage: fn(&Xlsx, &[BatchItem<'_>], &SemanticLimits) -> Option<BatchWrite>,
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
            stage(file, items, &self.limits.with_snapshot_budget(budget))?;
        let (step, ()) = wrap_xlsx(file, commit, ()).ok()?;
        let (results, _) = self
            .isolated(|edit| {
                edit.admit_published(step, Vec::new())?;
                edit.operations += items.len() - cells.len();
                for i in cells {
                    let item = &items[i];
                    let path = item.path.as_deref().ok_or_else(super::pending)?;
                    let props = item.props.as_ref().ok_or_else(super::pending)?;
                    results[i].0 = edit
                        .coalesce_set(path, props, i)?
                        .ok_or_else(super::pending)?;
                }
                Ok(results)
            })
            .ok()?;
        Some(results)
    }
}
