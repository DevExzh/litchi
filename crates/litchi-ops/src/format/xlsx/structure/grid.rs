//! Resolve worksheet positions before opening a native grid edit.

use super::*;
use crate::format::workbook::dimensions::Setter;
use crate::format::xlsx::spec::{COLUMN_WRITE_TABLE, ROW_WRITE_TABLE, write_only};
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
fn line(node: &NewNode<'_>, rows: bool) -> Result<Line> {
    let table = if rows {
        &ROW_WRITE_TABLE
    } else {
        &COLUMN_WRITE_TABLE
    };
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
            table
                .resolve(k)?
                .1
                .prepare(Operation::Set, value, |setter, v| {
                    match (setter, v) {
                        (Setter::Size, Some(Scalar::Length(h))) => {
                            result.row.height =
                                Some(xlsx::Height::new(h.points()).map_err(|_| bad())?)
                        },
                        (Setter::Size, Some(Scalar::Number(w))) => {
                            result.width = Some(xlsx::Width::new(w).map_err(|_| bad())?)
                        },
                        (Setter::Hidden, Some(Scalar::Bool(b))) => result.row.hidden = b,
                        (_, None) => {},
                        _ => return Err(bad()),
                    }
                    Ok(())
                })
                .map_err(|e| e.with_property_wire(k))?;
        }
    }
    Ok(result)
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
            let ws = source.workbook_ref().sheet(sheet)?.ok_or_else(bad)?;
            let (r, c) = ws.stored_extent()?.map_or((0, 0), |a| a.end());
            if rows {
                r.max(ws.rows()?.next_back().map_or(0, |r| r.index().get() + 1))
            } else {
                c.max(ws.columns()?.next_back().map_or(0, |c| c.index().get() + 1))
            }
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
        let line = line(node, rows)?;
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
        let row = line(&node, true).ok()?.row;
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
