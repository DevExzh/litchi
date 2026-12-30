//! Try an isolated group of independent, explicitly addressed sheet sizes
//! and direct scalar writes. Size changes preserve cell values and spans.

use super::{Edit, File, Result, pending, wrap_xlsb};
use crate::format::xlsb::{ChartRun, write::coalesce::Run};
use crate::path::{Path, PathArg};
use crate::{BatchItem, BatchMode, Code, TargetArg};

impl Edit {
    pub(crate) fn independent_xlsb_values(&self, count: usize) -> bool {
        matches!(&self.pending, super::RunState::XlsbCells(run) if run.independent_values(count))
    }

    /// Stage a new chart with the ones just before it. `None` leaves the
    /// item to the ordinary route.
    pub(super) fn append_xlsb_chart(
        &mut self,
        parent: &PathArg<'_>,
        node: &crate::NewNode<'_>,
        item: usize,
    ) -> Result<Option<Path<'static>>> {
        if !ChartRun::admits(node) || self.operations >= self.limits.max_operations() {
            return Ok(None);
        }
        self.check()?;
        if !matches!(self.pending, super::RunState::XlsbCharts(_)) {
            self.flush_pending()?;
            let File::Xlsb(file) = &self.current else {
                return Err(pending());
            };
            let budget = self
                .limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes);
            // The ordinary route reports why a file cannot be edited.
            let Ok(run) = ChartRun::new(file, self.limits.with_snapshot_budget(budget), item)
            else {
                return Ok(None);
            };
            self.begin(super::RunState::XlsbCharts(Box::new(run)))?;
        }
        let super::RunState::XlsbCharts(run) = &mut self.pending else {
            return Err(pending());
        };
        let path = run.add(parent, node)?;
        self.operations += usize::from(path.is_some());
        Ok(path)
    }

    pub(crate) fn xlsb_insertions(
        &mut self,
        items: &[(usize, BatchItem<'_>)],
        run: &mut crate::format::xlsb::Insertions,
    ) -> Result<Vec<Path<'static>>> {
        let File::Xlsb(file) = &self.current else {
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
            file.insert_group(&items[0].1, run, &self.limits.with_snapshot_budget(budget))?;
        let (step, ()) = wrap_xlsb(file, commit, ())?;
        self.admit_published(step, Vec::new())?;
        self.operations += paths.len();
        Ok(paths)
    }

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
            if props
                .iter()
                .any(|(k, _)| matches!(k.as_str(), "value" | "formula"))
            {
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
