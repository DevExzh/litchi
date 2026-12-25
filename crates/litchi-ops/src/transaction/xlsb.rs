//! Try an isolated group of independent, explicitly addressed sheet sizes
//! and direct scalar writes. Size changes preserve cell values and spans.

use super::{Edit, File, Result, pending, wrap_xlsb};
use crate::format::xlsb::write::coalesce::Run;
use crate::{BatchItem, BatchMode, Code, TargetArg};

impl Edit {
    pub(crate) fn xlsb_group(
        &mut self,
        items: &[(usize, BatchItem<'_>)],
        mode: BatchMode,
    ) -> Result<Vec<Result<bool>>> {
        let File::Xlsb(file) = &self.current else {
            return Err(pending());
        };
        let mut sizes = Vec::new();
        let mut cells = Vec::new();
        let mut results = vec![Ok(false); items.len()];
        // Resolve scalar targets and validate their payload before allocating
        // a worksheet replacement. A resize cannot move a cell or change its
        // value, so these plans remain valid on the resized worksheet.
        for (i, (index, item)) in items.iter().enumerate() {
            let props = item.props.as_ref().ok_or_else(pending)?;
            let path = item.path.as_deref().ok_or_else(pending)?;
            if props.iter().any(|(k, _)| k.as_str() == "value") {
                let plan = TargetArg::parse(path)
                    .and_then(|target| file.cell_plan(&target, props, &self.limits));
                match plan {
                    Ok(Some(plan)) => cells.push((i, plan)),
                    Ok(None) => return Err(pending().with_item(*index)),
                    Err(error)
                        if mode == BatchMode::BestEffort && error.code() == Code::InvalidValue =>
                    {
                        results[i] = Err(error.with_item(*index));
                    },
                    Err(error) => return Err(error.with_item(*index)),
                }
            } else {
                sizes.push((i, path, props));
            }
        }
        if !sizes.is_empty() {
            let budget = self
                .limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes);
            if let Some(commit) = file.resize(
                &sizes,
                &self.limits.with_snapshot_budget(budget),
                cells.first().map(|(i, _)| *i),
                mode,
                items[0].0,
                &mut results,
            )? {
                self.operations += commit.operations();
                let (step, ()) = wrap_xlsb(file, commit, ())?;
                self.admit_published(step, Vec::new())?;
            }
        }
        if let Some((_, first)) = cells.first() {
            let File::Xlsb(file) = &self.current else {
                return Err(pending());
            };
            let budget = self
                .limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes);
            let mut run = Run::new(file, first.target.sheet, &self.limits, budget)?;
            for (i, plan) in cells {
                if i >= results.len() {
                    break;
                }
                let index = items[i].0;
                results[i] = Ok(run
                    .stage(plan, index)
                    .map_err(|error| error.with_item(index))?);
                self.operations += 1;
            }
            self.begin(super::RunState::XlsbCells(run))?;
        }
        Ok(results)
    }
}
