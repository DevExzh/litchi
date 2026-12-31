//! Coalesced ODS cell writes and drawing formatting for batches and closure edits.
//!
//! Consecutive direct cell assignments (`value`, `text`, `clear`,
//! `formula`) to distinct coordinates share one leaf `Edit`: the run plans
//! each assignment against the snapshot it started from, keeps the
//! replacement cells per sheet, and stages them with one `set_cells` per
//! sheet when it is flushed. A repeated coordinate, a style or merge
//! assignment, a range, a query or any other verb closes the run, so every
//! operation still observes the result of the ones before it.
//!
//! Consecutive style changes to distinct drawings on a single sheet use
//! their own run. Its coordinates are the kind and index on that sheet.

use std::collections::BTreeMap;

use super::super::{charts::publish::Appends, feature_write};
use litchi_ods::{
    Cell,
    advanced::sheet_features::{DrawingKind, drawing::Assignment},
};

use super::{CellAssignments, Commit, Target, finish, stage_ordered_cells};
use crate::error::{Error, Result};
use crate::format::ods::{Nav, Ods};
use crate::props::Props;
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};

/// One planned cell replacement or drawing style change.
#[derive(Debug, Clone)]
pub(crate) struct Plan {
    sheet: u32,
    at: (u32, u32),
    /// The replacement, or `None` for an exact no-op.
    cell: Option<Cell>,
    drawing: Option<Assignment>,
    uses_cache: bool,
    bytes: usize,
}

impl Ods {
    /// Plan a direct single-cell content assignment for a coalesced run;
    /// `None` when the call takes the ordinary path.
    pub(crate) fn cell_plan(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if props.is_empty()
            || super::super::metadata::is_target(target)
            || props.len() > limits.max_operations()
        {
            return Ok(None);
        }
        // A batch resolves many coordinates of one snapshot: find each row
        // by binary search over the cached row runs.
        let node = crate::path::resolve::get(&Nav::with_indexed_rows(self), path)?;
        if let super::super::node::Item::Feature(feature) = node.item()
            && let Some(drawing) = feature_write::drawing_plan(self, feature, props)?
        {
            let bytes = drawing.format.iter().map(|(_, v)| v.len()).sum();
            return Ok(Some(Plan {
                sheet: node.sheet_position(),
                at: (
                    u32::from(drawing.kind == DrawingKind::Picture),
                    feature.index,
                ),
                cell: None,
                drawing: Some(drawing),
                uses_cache: false,
                bytes,
            }));
        }
        let Target::Cell { sheet, row, column } = Target::of(&node) else {
            return Ok(None);
        };
        let assignments = match CellAssignments::admit(props, false, self, Some(sheet)) {
            Ok(assignments) if assignments.is_content_only() => assignments,
            // The ordinary path reports the same admission error.
            Ok(_) | Err(_) => return Ok(None),
        };
        let existing = match &node.item() {
            super::super::node::Item::Cell(cell) => cell.cell,
            _ => None,
        };
        Ok(Some(Plan {
            sheet,
            at: (row, column),
            drawing: None,
            uses_cache: assignments.uses_cache(),
            cell: assignments.apply(
                existing,
                &node.sheet()?.name,
                None,
                None,
                self,
                (sheet, row, column),
            )?,
            bytes: assignments.charge(),
        }))
    }
}

/// A run of independent assignments over one base snapshot.
pub(crate) struct Run {
    base: Ods,
    charts: Option<Box<Appends>>,
    /// The wire index of each staged chart.
    chart_items: Vec<usize>,
    drawings: Vec<Assignment>,
    drawing_sheet: Option<u32>,
    cells: BTreeMap<u32, BTreeMap<(u32, u32), Cell>>,
    /// Every coordinate the run planned, including exact no-ops.
    planned: BTreeMap<(u32, u32, u32), usize>,
    first: Option<usize>,
    operations: usize,
    staged_bytes: usize,
    dates: bool,
    supplied: bool,
    limits: SemanticLimits,
}

impl Run {
    /// An empty run over `base`.
    pub(crate) fn new(base: &Ods, limits: &SemanticLimits) -> Result<Self> {
        base.admit_edit()?;
        Ok(Self {
            base: base.clone(),
            charts: None,
            chart_items: Vec::new(),
            drawings: Vec::new(),
            drawing_sheet: None,
            cells: BTreeMap::new(),
            planned: BTreeMap::new(),
            first: None,
            operations: 0,
            staged_bytes: 0,
            dates: false,
            supplied: false,
            limits: *limits,
        })
    }

    /// Plan against the run's base snapshot.
    pub(crate) fn cell_plan(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        if self.charts.is_some() {
            return Ok(None);
        }
        self.base.cell_plan(target, props, limits)
    }

    pub(crate) fn appending_charts(&self) -> bool {
        self.charts.is_some()
    }
    pub(crate) fn chart(
        &mut self,
        parent: &crate::PathArg<'_>,
        node: &crate::NewNode<'_>,
        item: usize,
    ) -> Result<Option<litchi_core::selector::Path<'static>>> {
        let path = Appends::append(&self.base, &mut self.charts, parent, node, &self.limits)?;
        if path.is_some() {
            self.first.get_or_insert(item);
            self.chart_items.push(item);
        }
        Ok(path)
    }
    /// Whether `plan` must start a new run: its coordinate was planned
    /// already, or it would exceed the staging budget.
    pub(crate) fn requires_barrier(&self, plan: &Plan, limits: &SemanticLimits) -> bool {
        (plan.uses_cache
            && !self.cells.is_empty()
            && plan.cell.as_ref().is_none_or(|c| c.formula.is_none()))
            || (self.operations > 0
                && self.drawing_sheet != plan.drawing.as_ref().map(|_| plan.sheet))
            || self
                .planned
                .contains_key(&(plan.sheet, plan.at.0, plan.at.1))
            || self.staged_bytes.saturating_add(plan.bytes) > limits.max_staged_bytes()
    }

    /// The wire index of the run's first operation.
    pub(crate) fn first_index(&self) -> Option<usize> {
        self.first
    }

    /// Stage `plan` as operation `index`; returns whether it changes the target.
    pub(crate) fn stage(&mut self, plan: Plan, index: usize) -> Result<bool> {
        let staged = self.staged_bytes.saturating_add(plan.bytes);
        if staged > self.limits.max_staged_bytes() {
            return Err(Error::from(TransactionError::Limit {
                kind: LimitKind::StagedBytes,
                observed: staged,
                maximum: self.limits.max_staged_bytes(),
            })
            .with_format(litchi_core::FileFormat::Ods));
        }
        self.staged_bytes = staged;
        self.first.get_or_insert(index);
        self.operations += 1;
        self.planned
            .insert((plan.sheet, plan.at.0, plan.at.1), index);
        if let Some(drawing) = plan.drawing {
            self.drawing_sheet = Some(plan.sheet);
            if drawing.format.is_empty() {
                return Ok(false);
            }
            self.drawings.push(drawing);
            return Ok(true);
        }
        let changed = plan.cell.is_some();
        if let Some(cell) = plan.cell {
            self.supplied |= plan.uses_cache;
            self.dates |= matches!(
                cell.value,
                litchi_ods::CellValue::Date(_) | litchi_ods::CellValue::Time(_)
            );
            self.cells
                .entry(plan.sheet)
                .or_default()
                .insert(plan.at, cell);
        }
        Ok(changed)
    }

    fn commit_cells(
        &self,
        mut cells: BTreeMap<u32, BTreeMap<(u32, u32), Cell>>,
        operations: usize,
    ) -> Result<Commit> {
        let mut edit = self.base.leaf_edit()?;
        if self.dates {
            super::date::format(&self.base, &mut edit, &mut cells)?;
        }
        stage_ordered_cells(&mut edit, cells, self.supplied.then_some(&self.planned))?;
        finish(&self.base, edit, operations, &self.limits)
    }

    // Native row checks can fail only when the run is published. Locate
    // the first failing prefix without replaying each successful edit.
    #[cold]
    fn failing_item(&self, mut error: Error) -> Error {
        let mut low = self.first.unwrap_or(0);
        let mut high = self.planned.values().copied().max().unwrap_or(low);
        while low < high {
            let mid = low + (high - low) / 2;
            let mut prefix = self.cells.clone();
            for (&sheet, cells) in &mut prefix {
                cells.retain(|&(row, col), _| self.planned[&(sheet, row, col)] <= mid);
            }
            match self.commit_cells(prefix, self.planned.values().filter(|&&i| i <= mid).count()) {
                Ok(_) => low = mid + 1,
                Err(e) => {
                    high = mid;
                    error = e;
                },
            }
        }
        error.with_item(low)
    }

    /// Commit the run as one leaf edit. A failure names its item.
    pub(crate) fn commit(mut self) -> Result<(Ods, Commit)> {
        if let Some(run) = self.charts {
            let commit = run.commit(&self.limits).map_err(|(error, index)| {
                match self.chart_items.get(index) {
                    Some(&item) => error.with_item(item),
                    None => error,
                }
            })?;
            return Ok((self.base, commit));
        }
        if !self.cells.is_empty() {
            let commit = if self.operations == 1 {
                let cells = std::mem::take(&mut self.cells);
                self.commit_cells(cells, self.operations)?
            } else {
                self.commit_cells(self.cells.clone(), self.operations)
                    .map_err(|e| self.failing_item(e))?
            };
            return Ok((self.base, commit));
        }
        let mut edit = self.base.leaf_edit()?;
        if let Some(sheet) = self.drawing_sheet
            && !self.drawings.is_empty()
        {
            let name = feature_write::sheet_name(&self.base, sheet)?;
            edit.format_sheet_drawings(&name, &self.drawings)
                .map_err(feature_write::native)?;
        }
        let commit = finish(&self.base, edit, self.operations, &self.limits)?;
        Ok((self.base, commit))
    }
}
