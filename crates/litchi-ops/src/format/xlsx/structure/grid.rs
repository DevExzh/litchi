//! Resolve worksheet positions before opening a native grid edit.

use super::*;
use crate::format::xlsx::spec::write_only;
use crate::registry::{Access, Constraint, Entry};
use crate::value::{Scalar, ValueType};
use xlsx::workbook::settings::{
    SheetLayout,
    grid::{Change, NewRow},
};

pub(in crate::format::xlsx) static COLS: Entry<()> = Entry {
    spec: write_only("cols", ValueType::Int),
    constraint: Constraint::Int { min: 0, max: 16384 },
    access: Access::Add(()),
    clear: false,
};

#[derive(Default)]
struct Line {
    row: NewRow,
    width: Option<xlsx::Width>,
    column: Option<u32>,
}

#[inline(never)]
fn line(file: &Xlsx, node: &NewNode<'_>, rows: bool) -> Result<Line> {
    let mut dimensions = crate::Props::new();
    let mut result = Line::default();
    let mut seen = [false; 3];
    for (key, value) in node.props().iter() {
        let k = key.as_str();
        static KEYS: [[&str; 3]; 2] = [["width", "hidden", "name"], ["height", "hidden", "cols"]];
        let Some(slot) = KEYS[usize::from(rows)]
            .iter()
            .position(|name| k.eq_ignore_ascii_case(name))
        else {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "unsupported property for worksheet insertion",
            )
            .with_property_wire(k));
        };
        if std::mem::replace(&mut seen[slot], true) {
            return Err(Error::new(
                Code::InvalidArgument,
                "duplicate worksheet insertion property",
            )
            .with_property_wire(k));
        }
        let bad = || {
            Error::new(Code::InvalidValue, "invalid worksheet insertion property")
                .with_property_wire(k)
        };
        if slot == 2 && rows {
            COLS.prepare(Operation::Add, value, |(), v| {
                let Some(Scalar::Int(n)) = v else {
                    return Err(bad());
                };
                result.row.cells = n as u32;
                Ok(())
            })
            .map_err(|e| e.with_property_wire(k))?;
        } else if slot == 2 {
            result.column = Some(
                litchi_sheet::Column::from_a1(value.as_text().ok_or_else(bad)?)
                    .map_err(|_| bad())?
                    .get(),
            );
        } else {
            dimensions.push(key.reborrow(), value.reborrow());
        }
    }
    if !dimensions.is_empty() {
        (result.row.height, result.width, result.row.hidden) =
            super::super::dimension_write::insert_layout(file, &dimensions, rows)?;
    }
    Ok(result)
}

fn tail(source: &xlsx::Package, sheet: usize, rows: bool) -> Result<u32> {
    let ws = source
        .workbook_ref()
        .sheet(sheet)?
        .ok_or_else(|| not_found("missing worksheet"))?;
    let (r, c) = ws.stored_extent()?.map_or((0, 0), |a| a.end());
    Ok(if rows {
        r.max(ws.rows()?.next_back().map_or(0, |r| r.index().get() + 1))
    } else {
        c.max(ws.columns()?.next_back().map_or(0, |c| c.index().get() + 1))
    })
}

#[inline(never)]
fn position(
    source: &xlsx::Package,
    sheet: usize,
    rows: bool,
    node: &NewNode<'_>,
    column: Option<u32>,
) -> Result<u32> {
    let bad = || out_of_range("worksheet insertion is outside the grid");
    let at = match node.placement() {
        None | Some(Placement::End) => {
            if let Some(n) = column {
                return Ok(n);
            }
            tail(source, sheet, rows)?
        },
        Some(Placement::Start) => 0,
        Some(Placement::Position(p)) => u32::try_from(p.get()).map_err(|_| bad())?,
        _ => return Err(refusal("use an index or append an XLSX row or column")),
    };
    if column.is_some_and(|n| n != at) {
        return Err(Error::new(
            Code::InvalidArgument,
            "column name conflicts with insertion index",
        )
        .with_property_wire("name"));
    }
    if at
        >= if rows {
            litchi_sheet::ROWS
        } else {
            litchi_sheet::COLUMNS
        }
    {
        return Err(bad());
    }
    Ok(at)
}

fn path(sheet: usize, rows: bool, at: u32) -> Path<'static> {
    let step = if rows {
        Step::new("row").with(Predicate::Index(Position::new(at as usize)))
    } else {
        crate::node::PathStep::column("col", at).to_step()
    };
    Path::from_steps([
        Step::new("sheet").with(Predicate::Index(Position::new(sheet))),
        step,
    ])
}

impl Xlsx {
    /// The index of a cut line is its final position. Anchors still
    /// address the old sheet, so detach the source before counting.
    #[cold]
    pub(super) fn reorder_line(
        &self,
        source: xlsx::Package,
        node: &Node<'_>,
        placement: &Placement<'_>,
        swap: bool,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let sheet = node.sheet_position();
        let rows = node.element() == Kind::Row;
        let mismatch = || refusal("move or swap two rows or two columns on the same worksheet");
        let from = node.number().ok_or_else(mismatch)? - 1;
        let last = || tail(&source, sheet, rows).map(|n| n.saturating_sub(1));
        let bad = || out_of_range("the move destination is outside the worksheet");
        let index = |p: Position| u32::try_from(p.get()).map_err(|_| bad());
        let to = match placement {
            Placement::Start => 0,
            Placement::End => last()?,
            Placement::Position(p) => index(*p)?,
            Placement::Before(path) | Placement::After(path) => {
                let other = resolve_path(self, path)?;
                if other.element() != node.element() || other.sheet_position() != sheet {
                    return Err(mismatch());
                }
                let at = other.number().ok_or_else(mismatch)? - 1;
                if swap || at == from {
                    at
                } else {
                    at - u32::from(at > from) + u32::from(matches!(placement, Placement::After(_)))
                }
            },
            Placement::Into(path, pos) => {
                if sheet_position(&resolve_path(self, path)?)? != sheet {
                    return Err(mismatch());
                }
                match pos {
                    Some(p) => index(*p)?,
                    None => last()?,
                }
            },
        };
        if to
            >= if rows {
                litchi_sheet::ROWS
            } else {
                litchi_sheet::COLUMNS
            }
        {
            return Err(bad());
        }
        check_grid_limits(if swap { 2 } else { 1 }, limits)?;
        self.grid_edit(
            source,
            sheet,
            Change::Reorder {
                rows,
                from,
                to,
                swap,
            },
            limits,
        )
    }

    fn grid_edit(
        &self,
        source: xlsx::Package,
        sheet: usize,
        change: Change<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let budget = limits.max_snapshot_bytes();
        let native = source.edit_grid(
            sheet,
            change,
            xlsx::EditOptions::default().with_max_retained_bytes(budget),
        )?;
        self.check_source()?;
        if !native.diagnostics().changed() {
            return Err(not_found("no worksheet records or references would move"));
        }
        let (target, patch) = native.into_parts();
        let after = self.adopt_workbook(target.clone());
        Commit::from_metadata(
            self,
            after,
            source,
            target,
            true,
            1,
            patch.retained_bytes(),
            budget,
        )
    }

    #[cold]
    pub(super) fn add_line(
        &self,
        source: xlsx::Package,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        rows: bool,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let sheet = sheet_position(&resolve_path(self, parent)?)?;
        let line = line(self, node, rows)?;
        let at = position(&source, sheet, rows, node, line.column)?;
        check_grid_limits(line.row.cells.max(1) as usize, limits)?;
        let change = if rows {
            Change::Rows(at, std::slice::from_ref(&line.row))
        } else {
            Change::Column(at, line.width, line.row.hidden)
        };
        Ok((
            self.grid_edit(source, sheet, change, limits)?,
            path(sheet, rows, at),
        ))
    }

    #[cold]
    pub(super) fn remove_lines(
        &self,
        source: &xlsx::Package,
        target: &TargetArg<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        let [parent, last] = path.path().steps() else {
            return Ok(None);
        };
        let mut layout = SheetLayout::default();
        let span = last.name();
        let (sheet, rows, start, end) = if last.predicates().is_empty()
            && span.contains(':')
            && last.cell_range().is_none()
            && (layout.repeat_rows(span) || layout.repeat_columns(span))
        {
            let sheet = sheet_position(&resolve_path(
                self,
                &PathArg::from(Path::from_steps([parent.clone()])),
            )?)?;
            if let Some((a, b)) = layout.title_rows {
                (sheet, true, a.get(), b.get())
            } else {
                let (a, b) = layout.title_columns.unwrap();
                (sheet, false, a.get(), b.get())
            }
        } else if matches!(
            crate::path::vocabulary::WORKBOOK.canonical(span),
            Some("row" | "col")
        ) {
            let node = resolve_path(self, path)?;
            let n = node
                .number()
                .ok_or_else(|| refusal("select a worksheet row or column"))?
                - 1;
            (node.sheet_position(), node.element() == Kind::Row, n, n)
        } else {
            return Ok(None);
        };
        let count = end - start + 1;
        check_grid_limits(count as usize, limits)?;
        self.grid_edit(
            source.clone(),
            sheet,
            Change::Delete { rows, start, count },
            limits,
        )
        .map(Some)
    }

    #[cold]
    pub(crate) fn shift_cells(
        &self,
        target: PathArg<'_>,
        up: bool,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        self.0.owner.finish(|| {
            let source = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
            let node = resolve_path(self, &target)?;
            let area = if let Some((_, at)) = node.write_cell_target() {
                xlsx::Rect::single(at)
            } else {
                node.write_range_target()
                    .ok_or_else(|| refusal("shift requires a cell or range"))?
                    .1
            };
            check_grid_limits(
                (area.rows() as usize).saturating_mul(area.columns() as usize),
                limits,
            )?;
            self.grid_edit(
                source,
                node.sheet_position(),
                Change::Cells { area, up },
                limits,
            )
            .map_err(|error| match error.code() {
                Code::UnsupportedCapability | Code::DocumentProtected => {
                    error.caused_by_argument(Code::UnsupportedProperty)
                },
                _ => error,
            })
        })
    }
}

#[cold]
pub(crate) fn insert_batch(
    file: &Xlsx,
    items: &[crate::BatchItem<'_>],
    limits: &SemanticLimits,
    at: &mut usize,
) -> Option<super::super::BatchWrite> {
    let source = file
        .editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())
        .ok()?;
    let mut lines = Vec::new();
    let mut outcomes = Vec::new();
    let mut start = 0;
    let mut sheet = 0;
    let mut reverse = false;
    let mut expanded = 0;
    for (i, item) in items.iter().enumerate() {
        *at = i;
        let crate::batch::BatchOp::Add { parent, node } =
            crate::batch::BatchOp::try_from(item).ok()?
        else {
            return None;
        };
        if i == 0 {
            sheet = sheet_position(&resolve_path(file, &parent).ok()?).ok()?;
            start = position(&source, sheet, true, &node, None).ok()?;
        }
        let pos = match node.placement() {
            Some(Placement::Position(p)) => u32::try_from(p.get()).ok()?,
            None | Some(Placement::End) if item.index == items[0].index => start + i as u32,
            _ => return None,
        };
        if i == 1 {
            reverse = pos == start;
        }
        if pos != if reverse { start } else { start + i as u32 }
            || start + i as u32 >= litchi_sheet::ROWS
        {
            return None;
        }
        let row = line(file, &node, true).ok()?.row;
        expanded += row.cells.max(1) as usize;
        check_grid_limits(expanded, limits).ok()?;
        lines.push(row);
        outcomes.push((true, Some(Box::new(path(sheet, true, pos)))));
    }
    *at = items.len();
    if reverse {
        lines.reverse();
    }
    Some((
        file.grid_edit(source, sheet, Change::Rows(start, &lines), limits)
            .ok()?,
        outcomes,
        Vec::new(),
    ))
}

/// Each item addresses the sheet the preceding item left behind. Cell
/// removals keep their original coordinates. Line deletions are resolved
/// together by the native grid editor.
pub(crate) fn remove_batch(
    file: &Xlsx,
    items: &[crate::BatchItem<'_>],
    limits: &SemanticLimits,
    at: &mut usize,
) -> Option<super::super::BatchWrite> {
    use super::super::write::CellTarget;
    let budget = limits.max_snapshot_bytes();
    let source = file.editor_for_write_with_snapshot_limit(budget).ok()?;
    let owner = file.adopt_workbook(source.clone());
    let mut results = Vec::with_capacity(items.len());
    let mut cells = Vec::new();
    let mut seen = std::collections::HashSet::new();
    let mut positions = Vec::new();
    let mut sheet = 0;
    let mut kind = Kind::Cell;
    let mut end = 0;
    let mut dense_tail = false;
    for (i, item) in items.iter().enumerate() {
        *at = i;
        check_grid_limits(i + 1, limits).ok()?;
        let crate::batch::BatchOp::Remove { target } =
            crate::batch::BatchOp::try_from(item).ok()?
        else {
            return None;
        };
        let path = target.path()?;
        if path.path().steps().len() != 2 {
            return None;
        }
        let node = resolve_path(&owner, path).ok()?;
        if i == 0 {
            sheet = node.sheet_position();
            kind = node.element();
            if kind != Kind::Cell {
                end = tail(&source, sheet, kind == Kind::Row).ok()?;
            }
        }
        if sheet != node.sheet_position() || kind != node.element() {
            return None;
        }
        let changed = if let Some((_, address)) = node.write_cell_target() {
            let cell = CellTarget { sheet, address };
            let ws = source.workbook_ref().sheet(sheet).ok()??;
            if ws.array_at(address).ok()?.is_some() {
                // A batch of partial removals cannot become a whole-array edit.
                return None;
            }
            let stored = ws.cell(address).ok()?.stored().is_some();
            if stored && seen.insert(cell) {
                cells.push(cell);
                true
            } else {
                false
            }
        } else {
            let n = node.number()?.checked_sub(1)?;
            end = end.checked_sub(1)?;
            if n > end {
                return None;
            }
            // After removing the last record of a sparse axis, trailing
            // gaps might make a later removal a no-op. Prove a dense suffix
            // once or close the group at the first uncertain command.
            if n == end && !dense_tail && i + 1 < items.len() {
                let ws = source.workbook_ref().sheet(sheet).ok()??;
                let high = end as usize + i + 1;
                let low = high.saturating_sub(items.len());
                let mut occupied = vec![false; high - low];
                let mut mark = |n: u32| {
                    if let Some(slot) = occupied.get_mut((n as usize).wrapping_sub(low)) {
                        *slot = true;
                    }
                };
                if kind == Kind::Row {
                    for row in ws.rows().ok()? {
                        mark(row.index().get());
                    }
                } else {
                    for col in ws.columns().ok()? {
                        mark(col.index().get());
                    }
                    if let Some(area) = ws.stored_extent().ok()? {
                        for (a, _) in ws.cells(area).ok()? {
                            mark(a.column().get());
                        }
                    }
                }
                if occupied.contains(&false) {
                    return None;
                }
                dense_tail = true;
            }
            positions.push(n);
            true
        };
        results.push((changed, None));
    }
    *at = items.len();
    let commit = if kind == Kind::Cell {
        let native = remove_cells(&source, &cells, budget).ok()?;
        Commit::from_native_with_limit(file, source, native, budget).ok()?
    } else {
        file.grid_edit(
            source,
            sheet,
            Change::DeleteLines {
                rows: kind == Kind::Row,
                positions: &positions,
            },
            limits,
        )
        .ok()?
    };
    Some((commit, results, Vec::new()))
}

/// The command grouper checked the envelope, direction and fixed coordinate.
/// Resolve the sheet once and map all successive positions in worksheet order.
pub(crate) fn shift_batch(
    file: &Xlsx,
    items: &[crate::BatchItem<'_>],
    limits: &SemanticLimits,
    at: &mut usize,
) -> Option<super::super::BatchWrite> {
    let source = file
        .editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())
        .ok()?;
    let first = items.first()?;
    let path = PathArg::parse(first.path.as_deref()?).ok()?;
    if path.path().steps().len() != 2 {
        return None;
    }
    let (sheet, cell) = resolve_path(file, &path).ok()?.write_cell_target()?;
    let up = first.props.as_ref()?.as_slice()[0]
        .1
        .as_text()?
        .eq_ignore_ascii_case("up");
    let mut positions = Vec::with_capacity(items.len());
    for (i, item) in items.iter().enumerate() {
        *at = i;
        check_grid_limits(i + 1, limits).ok()?;
        let address =
            litchi_sheet::Cell::from_a1(item.path.as_deref()?.rsplit_once('/')?.1).ok()?;
        positions.push(if up {
            address.row().get()
        } else {
            address.column().get()
        });
    }
    *at = items.len();
    let change = Change::DeleteBand {
        area: xlsx::Rect::single(cell),
        up,
        positions: &positions,
    };
    Some((
        file.grid_edit(source, sheet, change, limits).ok()?,
        vec![(true, None); items.len()],
        Vec::new(),
    ))
}
