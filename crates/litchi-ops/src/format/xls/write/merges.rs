//! Cell, range and worksheet merge assignments.

use litchi_core::FileFormat;
use litchi_xls::sheet_features::{Area, edit::MergeChange};

use super::super::{
    Nav, Xls,
    feature_write::{native, parse_area},
    node::Item,
    structure,
};
use super::{StepPatch, WriteCommit, duplicate_cell_property, set_cells_with_limits};
use crate::error::{Code, Error, Result};
use crate::format::workbook::merge::{MergeWord, merge_word};
use crate::props::{PropValue, Props};
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;

fn invalid(message: &'static str) -> Error {
    Error::new(Code::InvalidValue, message)
        .with_format(FileFormat::Xls)
        .with_property_wire("merge")
}

/// The word in a merge value, if it does not list ranges.
pub(super) fn word(value: &PropValue<'_>) -> Option<MergeWord> {
    match value {
        PropValue::Bool(true) => Some(MergeWord::Merge),
        PropValue::Bool(false) | PropValue::Null => Some(MergeWord::Unmerge),
        PropValue::Text(text) => merge_word(text),
        _ => None,
    }
}

/// A decoded assignment that owns its ranges.
pub(super) enum Change {
    Add(Vec<Area>),
    Remove(Area),
    Anchor(u16, u16),
    Sweep(Area),
}

/// Decode a merge value for the sheet, range or cell it is set on.
pub(super) fn decode(
    node: &super::Node<'_>,
    value: &PropValue<'_>,
    limits: &SemanticLimits,
) -> Result<Change> {
    let rect = match node.item() {
        Item::Range(range) => {
            let (r, c, end, last) = range.rect;
            Some(Area::new(r as u16, c as u16, end as u16, last as u16))
        },
        Item::Cell(_) => None,
        Item::Sheet(s) if s.handle.is_grid() => None,
        _ => return Err(invalid("specify a cell, range or worksheet")),
    };
    structure::admit(1, value.as_text().map_or(64, |t| t.len().max(64)), limits)?;
    Ok(match (word(value), rect) {
        (Some(MergeWord::Merge), Some(rect)) => Change::Add(vec![rect]),
        (Some(MergeWord::Merge), None) => return Err(invalid("merge=true requires a range")),
        (Some(MergeWord::Unmerge), Some(rect)) => Change::Remove(rect),
        (Some(MergeWord::Unmerge), None) => match node.item() {
            Item::Cell(c) => {
                let (row, col) = c.at();
                Change::Anchor(row as u16, col as u16)
            },
            _ => return Err(invalid("unmerge requires a range or anchor cell")),
        },
        (Some(MergeWord::Sweep), Some(rect)) => Change::Sweep(rect),
        (Some(MergeWord::Sweep), None) => return Err(invalid("sweep requires a range")),
        (None, _) => {
            let list = ranges(value, limits)?;
            if rect.is_some_and(|r| list.as_slice() != [r]) {
                return Err(invalid("a range merge must match the addressed range"));
            }
            Change::Add(list)
        },
    })
}

pub(super) fn has_merge(props: &Props<'_>) -> bool {
    props.iter().any(|(k, _)| k.eq_ignore_ascii_case("merge"))
}

pub(super) fn check_anchor(file: &Xls, sheet: usize, at: (u32, u32)) -> Result<()> {
    if let Some(r) = file.cell_merge(sheet, at)
        && (u32::from(r.first_row), u32::from(r.first_column)) != at
    {
        return Err(invalid("a covered cell cannot accept a value"));
    }
    Ok(())
}

pub(super) fn ranges(value: &PropValue<'_>, limits: &SemanticLimits) -> Result<Vec<Area>> {
    let text = value
        .as_text()
        .ok_or_else(|| invalid("specify an A1 range or list of ranges"))?;
    structure::admit(1, text.len(), limits)?;
    let mut ranges = Vec::new();
    for part in text.split(',') {
        let n = ranges.len() + 1;
        structure::admit(n, text.len().max(n * 64), limits)?;
        let area =
            parse_area(part).ok_or_else(|| invalid("expected an A1 range inside A1:IV65536"))?;
        ranges.push(area);
    }
    Ok(ranges)
}

pub(super) fn set(
    file: &Xls,
    target: TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let mut value = None;
    let mut rest = Props::new();
    for (key, v) in props.iter() {
        if key.eq_ignore_ascii_case("merge") {
            if value.replace(v).is_some() {
                return Err(duplicate_cell_property("merge"));
            }
        } else {
            rest.push(key.reborrow(), v.reborrow());
        }
    }
    let value = value.ok_or_else(|| invalid("missing merge value"))?;
    let path = target
        .path()
        .ok_or_else(|| invalid("specify a cell, range or sheet path"))?;
    let node = crate::path::resolve::get(&Nav::coordinates(file), path)?;
    let sheet = node.sheet_position();
    if matches!(node.item(), Item::Sheet(_)) && !rest.is_empty() {
        return Err(invalid("specify a cell, range or worksheet"));
    }
    let request = decode(&node, value, limits)?;
    let change = match &request {
        Change::Add(list) => MergeChange::Add(list),
        Change::Remove(rect) => MergeChange::Remove(std::slice::from_ref(rect)),
        Change::Anchor(row, col) => MergeChange::Anchor(*row, *col),
        Change::Sweep(rect) => MergeChange::Sweep(*rect),
    };
    // An unchanged merge still covers its followers. Native validation checks
    // new rectangles, so check companion writes against existing geometry here.
    if rest.iter().any(|(key, _)| {
        ["value", "text", "formula"]
            .iter()
            .any(|k| key.eq_ignore_ascii_case(k))
    }) {
        match node.item() {
            Item::Cell(c) => check_anchor(file, sheet, c.at())?,
            Item::Range(_) if matches!(change, MergeChange::Add(_)) => {
                return Err(invalid("write the value to the top-left cell of a merge"));
            },
            _ => {},
        }
    }
    let prior = if rest.is_empty() {
        None
    } else {
        Some(set_cells_with_limits(file, target, &rest, limits)?)
    };
    apply(file, sheet, change, prior, limits)
}

pub(super) fn apply(
    file: &Xls,
    sheet: usize,
    change: MergeChange<'_>,
    prior: Option<WriteCommit>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let (base, budget) = prior.as_ref().map_or((file, *limits), |c| {
        (
            &c.after,
            limits
                .with_snapshot_budget(limits.max_snapshot_bytes().saturating_sub(c.snapshot_bytes)),
        )
    });
    let mut edit = base.feature_edit(budget.max_snapshot_bytes())?;
    edit.change_merges(sheet, change)
        .map_err(|e| native(e).with_property_wire("merge"))?;
    if let Some(commit) = prior {
        return commit.with_features(edit, limits);
    }
    file.publish_features(edit.commit().map_err(native)?, limits)
}

impl WriteCommit {
    pub(in crate::format::xls) fn with_features(
        mut self,
        edit: super::SheetEdit,
        limits: &SemanticLimits,
    ) -> Result<Self> {
        let native = edit.commit().map_err(native)?;
        if native.diagnostics().changed() {
            self.after.admit_edit()?;
            let (package, patch) = native.into_parts();
            self.snapshot_bytes = self.snapshot_bytes.saturating_add(patch.retained_bytes());
            if self.snapshot_bytes > limits.max_snapshot_bytes() {
                return Err(super::snapshot_limit(
                    self.snapshot_bytes,
                    limits.max_snapshot_bytes(),
                ));
            }
            self.after = self.after.with_package(package)?;
            self.patch = StepPatch::Sequence(Box::new((self.patch, StepPatch::Features(patch))));
        }
        Ok(self)
    }
}

impl super::Node<'_> {
    /// Replay geometry once, after the sheet's cell values and styles.
    pub(crate) fn dump_merges(&self) -> Result<Option<String>> {
        use litchi_core::sheet::{Cell as _, CellValue};
        use litchi_xls::sheet_features::edit::MergeIndex;
        use litchi_xls::worksheet::StoredCellView;
        let Item::Sheet(sheet) = self.item() else {
            return Ok(None);
        };
        if !sheet.handle.is_grid() {
            return Ok(None);
        }
        let grid = sheet.handle.eager_worksheet()?;
        let ranges = grid.merged_cells();
        if ranges.is_empty() {
            return Ok(None);
        }
        if ranges.len() > SemanticLimits::default().max_expanded_targets() {
            return Err(invalid("too many merged ranges"));
        }
        let index =
            MergeIndex::new(ranges.iter().copied().map(Area::from).collect()).map_err(native)?;
        for cell in grid.stored_cell_views() {
            if let StoredCellView::Cell(c) = cell
                && (c.is_formula() || !matches!(c.value(), CellValue::Empty))
                && let Some(r) = index.covering(c.row() as u16, c.column() as u16)
                && (u32::from(r.first_row), u32::from(r.first_column)) != (c.row(), c.column())
            {
                return Err(invalid("a merged range covers a stored value"));
            }
        }
        let mut list = String::new();
        for r in ranges {
            if !list.is_empty() {
                list.push(',');
            }
            list.push_str(&super::super::features::area_label((*r).into()));
        }
        Ok(Some(list))
    }
}
