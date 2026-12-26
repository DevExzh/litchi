//! Publish the lists of a DOCX dump together.
use std::collections::HashMap;

use super::{Edit, File, Path, Result, SemanticLimits, docx_step};
use crate::format::docx::ListAdd;

/// The paths of the new elements, and the new identifiers of the instances
/// whose own were in use.
pub(crate) type AddedLists = (Vec<Path<'static>>, HashMap<i64, i64>);

impl Edit {
    /// `None` when the commands go to the ordinary writer one by one.
    pub(crate) fn docx_lists(&mut self, items: &[ListAdd<'_>]) -> Result<Option<AddedLists>> {
        self.flush_pending()?;
        let File::Docx(base) = &self.current else {
            return Ok(None);
        };
        if self.limits != SemanticLimits::default()
            || items.len() > self.limits.max_operations().saturating_sub(self.operations)
        {
            return Ok(None);
        }
        let budget = (self.limits.max_snapshot_bytes()).saturating_sub(self.snapshot_bytes);
        let Some(added) = base.add_lists(items, budget) else {
            return Ok(None);
        };
        let step = docx_step(base, added.commit, false);
        if step.snapshot_bytes > budget {
            return Ok(None);
        }
        self.admit_published(step, Vec::new())?;
        self.operations += items.len();
        Ok(Some((added.paths, added.renamed)))
    }
}
