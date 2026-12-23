//! Try an isolated group of independent, explicitly addressed sheet sizes
//! and direct scalar writes. Size changes preserve cell values and spans.

use super::{Edit, File, Result, pending, wrap_xlsb};
use crate::BatchItem;

impl Edit {
    pub(crate) fn xlsb_group(&mut self, items: &[(usize, BatchItem<'_>)]) -> Result<Vec<bool>> {
        let File::Xlsb(file) = &self.current else {
            return Err(pending());
        };
        let mut requests = Vec::new();
        let mut positions = Vec::new();
        for (i, (_, item)) in items.iter().enumerate() {
            let props = item.props.as_ref().ok_or_else(pending)?;
            if props.iter().any(|(k, _)| k.as_str() == "value") {
                continue;
            }
            requests.push((item.path.as_deref().ok_or_else(pending)?, props));
            positions.push(i);
        }
        let mut changed = vec![false; items.len()];
        if !requests.is_empty() {
            let budget = self
                .limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes);
            let (commit, changes) = file.resize(
                &requests,
                &self.limits,
                budget,
                requests.len() != items.len(),
            )?;
            let (step, ()) = wrap_xlsb(file, commit, ())?;
            self.admit_published(step, Vec::new())?;
            self.operations += requests.len();
            for (i, change) in positions.into_iter().zip(changes) {
                changed[i] = change;
            }
        }
        for (i, (index, item)) in items.iter().enumerate() {
            let props = item.props.as_ref().ok_or_else(pending)?;
            if props.iter().any(|(k, _)| k.as_str() == "value") {
                changed[i] = self
                    .coalesce_set(item.path.as_deref().ok_or_else(pending)?, props, *index)?
                    .ok_or_else(pending)?;
            }
        }
        Ok(changed)
    }
}
