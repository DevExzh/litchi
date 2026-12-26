//! Worksheet line edits. Adjacent additions share one workbook edit.

use super::super::{spec, write};
use super::{
    Code, Commit, Error, FeatureEdit, Item, Nav, NewNode, Node, NodePlacement, Operation, Path,
    Position, Predicate, Result, Scalar, SemanticLimits, Step, Xlsb, authored,
};
use crate::format::workbook::dimensions::COLUMN_WRITE_TABLE;
use crate::path::resolve;
use crate::registry::{Access, Constraint, Entry};
use crate::value::ValueType;
use litchi_sheet::{COLUMNS, Column, ROWS};
use litchi_xlsb::sheet::settings::{Edit, Line};

pub(in crate::format::xlsb) static COLS: Entry<()> = Entry {
    spec: spec::write_only("cols", ValueType::Int),
    constraint: Constraint::Int { min: 0, max: 16384 },
    access: Access::Add(()),
    clear: false,
};

#[cold]
fn grid_error(err: litchi_xlsb::package::PackageError) -> Error {
    if let litchi_xlsb::package::PackageError::Refused(reason) = err {
        super::error(Code::UnsupportedCapability, reason.reason())
    } else {
        authored(err)
    }
}

fn plan(node: &NewNode<'_>, rows: bool) -> Result<(Option<u32>, Line)> {
    let table = if rows {
        &spec::ROW_WRITE_TABLE
    } else {
        &COLUMN_WRITE_TABLE
    };
    let mut seen = [false; 3];
    let mut line = Line::default();
    let mut position = None;
    for (key, value) in node.props().iter() {
        let k = key.as_str();
        let bad = || {
            Error::new(Code::InvalidValue, "invalid worksheet insertion property")
                .with_property_wire(k)
        };
        let extra = k.eq_ignore_ascii_case(if rows { "cols" } else { "name" });
        let slot = if extra {
            2
        } else {
            table
                .lookup(k)
                .filter(|(i, _)| *i < 2)
                .ok_or_else(|| {
                    Error::new(
                        Code::UnsupportedProperty,
                        "unsupported worksheet insertion property",
                    )
                    .with_property_wire(k)
                })?
                .0
        };
        if std::mem::replace(&mut seen[slot], true) {
            return Err(Error::new(
                Code::InvalidArgument,
                "duplicate worksheet insertion property",
            )
            .with_property_wire(k));
        }
        if extra && !rows {
            position = Some(
                Column::from_a1(value.as_text().ok_or_else(bad)?)
                    .map_err(|_| bad())?
                    .get(),
            );
        } else if extra {
            COLS.prepare(Operation::Add, value, |(), v| {
                let Some(Scalar::Int(n)) = v else {
                    return Err(bad());
                };
                line.cells = n as u32;
                Ok(())
            })
            .map_err(|e| e.with_property_wire(k))?;
        } else {
            if !rows
                && slot == 0
                && let Some(raw) = value.as_text()
                && raw.trim().ends_with(|c: char| c.is_ascii_alphabetic())
                && crate::value::Length::parse(raw).is_ok_and(|n| n.emu() >= 0)
            {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "specify width in character units",
                )
                .with_property_wire(k));
            }
            table
                .resolve(k)?
                .1
                .prepare(Operation::Set, value, |_, v| {
                    match v {
                        Some(Scalar::Number(n)) => line.size = Some((n * 256.).round() as u16),
                        Some(Scalar::Length(n)) => {
                            line.size = Some((n.points() * 20.).round() as u16)
                        },
                        Some(Scalar::Bool(v)) => line.hidden = v,
                        None => {},
                        _ => return Err(bad()),
                    }
                    Ok(())
                })
                .map_err(|e| e.with_property_wire(k))?;
        }
    }
    let outside = || Error::new(Code::OutOfRange, "worksheet insertion is outside the grid");
    let at = match node.placement() {
        Some(NodePlacement::Start) => Some(0),
        Some(NodePlacement::Position(p)) => Some(u32::try_from(p.get()).map_err(|_| outside())?),
        Some(NodePlacement::End) | None => position,
        _ => {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "use an index or append a row or column",
            ));
        },
    };
    if position.is_some() && position != at {
        return Err(Error::new(
            Code::InvalidArgument,
            "column name conflicts with insertion index",
        )
        .with_property_wire("name"));
    }
    if at.is_some_and(|at| at >= if rows { ROWS } else { COLUMNS }) {
        return Err(outside());
    }
    Ok((at, line))
}

fn tail(parent: &Node<'_>, rows: bool) -> Result<u32> {
    let Item::Sheet(sheet) = parent.item() else {
        return Err(Error::new(Code::UnsupportedType, "select a worksheet"));
    };
    let grid = sheet.grid()?;
    let ws = grid.full()?.worksheet();
    let (r, c) = grid.extents()?.map_or((0, 0), |a| a.end());
    Ok(if rows {
        r.max(ws.row_infos().last().map_or(0, |v| v.row + 1))
    } else {
        c.max(
            ws.column_infos()
                .iter()
                .map(|v| v.last_column + 1)
                .max()
                .unwrap_or(0),
        )
    })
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

impl Xlsb {
    pub(in crate::format::xlsb) fn add_line(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        rows: bool,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let (at, line) = plan(node, rows)?;
        let at = match at {
            Some(i) => i,
            None => tail(parent, rows)?,
        };
        let sheet = parent.sheet_position();
        let commit = self.insert_lines(sheet, rows, at, &[line], limits)?;
        Ok((commit, path(sheet, rows, at)))
    }

    fn insert_lines(
        &self,
        sheet: usize,
        rows: bool,
        at: u32,
        lines: &[Line],
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        write::check_remove_limits(lines.iter().map(|v| v.cells.max(1) as usize).sum(), limits)?;
        let budget = limits.max_snapshot_bytes();
        let editor = self.editor_for_write()?;
        let mut edit = Edit::open(&editor, budget)?;
        edit.insert_lines(sheet, rows, at, lines)
            .map_err(grid_error)?;
        self.publish(edit, lines.len(), budget)
    }
}

impl Xlsb {
    pub(crate) fn insert_group(
        &self,
        items: &[(usize, crate::BatchItem<'_>)],
        limits: &SemanticLimits,
    ) -> Result<(Commit, Vec<Path<'static>>)> {
        let bad = || {
            Error::new(
                Code::InvalidArgument,
                "expected consecutive worksheet insertions",
            )
        };
        self.admit_edit()?;
        let mut lines = Vec::new();
        let mut paths = Vec::new();
        let mut reverse = false;
        let mut append = false;
        let mut sheet = 0;
        let mut start = 0;
        let rows = items[0]
            .1
            .kind
            .as_deref()
            .is_some_and(|s| s.eq_ignore_ascii_case("row"));
        for (i, (_, item)) in items.iter().enumerate() {
            let crate::batch::BatchOp::Add { parent, node } =
                crate::batch::BatchOp::try_from(item)?
            else {
                return Err(bad());
            };
            let (n, line) = plan(&node, rows)?;
            if i == 0 {
                let parent = resolve::get(&Nav::new(self), &parent)?;
                if !matches!(parent.item(), Item::Sheet(_)) {
                    return Err(bad());
                }
                sheet = parent.sheet_position();
                append = n.is_none();
                start = match n {
                    Some(n) => n,
                    None => tail(&parent, rows)?,
                };
            }
            let next = start.checked_add(i as u32).ok_or_else(bad)?;
            let at = n.unwrap_or(next);
            if i == 1 {
                reverse = at == start;
            }
            if at != if reverse { start } else { next } || n.is_none() != append {
                return Err(bad());
            }
            lines.push(line);
            paths.push(path(sheet, rows, at));
        }
        if reverse {
            lines.reverse();
        }
        Ok((
            self.insert_lines(sheet, rows, start, &lines, limits)?,
            paths,
        ))
    }
}

fn band(s: &str) -> Option<(bool, u32, u32)> {
    let (a, b) = s.split_once(':')?;
    let line = |v: &str| {
        v.strip_prefix('$')
            .unwrap_or(v)
            .parse::<u32>()
            .ok()?
            .checked_sub(1)
    };
    let (rows, a, b) = if let (Some(first), Some(last)) = (line(a), line(b)) {
        (true, first, last)
    } else {
        (
            false,
            Column::from_a1(a).ok()?.get(),
            Column::from_a1(b).ok()?.get(),
        )
    };
    (a <= b && b < if rows { ROWS } else { COLUMNS }).then(|| (rows, a, b - a + 1))
}

impl Xlsb {
    pub(in crate::format::xlsb) fn change_line(
        &self,
        path: &crate::path::PathArg<'_>,
        placement: Option<&NodePlacement<'_>>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let [parent, last] = path.path().steps() else {
            return Ok(None);
        };
        let nav = Nav::new(self);
        let bad = || {
            Error::new(
                Code::UnsupportedCapability,
                "select a row or column on the same worksheet",
            )
        };
        let (sheet, rows, at, count) = if placement.is_none()
            && last.predicates().is_empty()
            && last.cell_range().is_none()
            && let Some((rows, at, count)) = band(last.name())
        {
            let p = crate::path::PathArg::from(Path::from_steps([parent.clone()]));
            let parent = resolve::get(&nav, &p)?;
            if !matches!(parent.item(), Item::Sheet(_)) {
                return Err(bad());
            }
            (parent.sheet_position(), rows, at, count)
        } else if matches!(
            crate::path::vocabulary::WORKBOOK.canonical(last.name()),
            Some("row" | "col")
        ) {
            let target = resolve::get(&nav, path)?;
            let (rows, at) = match target.item() {
                Item::Row(r) => (true, r.index),
                Item::Column(c) => (false, c.index),
                _ => return Err(bad()),
            };
            (target.sheet_position(), rows, at, 1)
        } else {
            return Ok(None);
        };
        write::check_remove_limits(count as usize, limits)?;
        let budget = limits.max_snapshot_bytes();
        let editor = self.editor_for_write()?;
        let mut edit = Edit::open(&editor, budget)?;
        let changed = if let Some(dest) = placement {
            let to = match dest {
                NodePlacement::Start => 0,
                NodePlacement::Position(p) => u32::try_from(p.get()).map_err(|_| bad())?,
                NodePlacement::Before(anchor) | NodePlacement::After(anchor) => {
                    let anchor = resolve::get(&nav, anchor)?;
                    if anchor.sheet_position() != sheet {
                        return Err(bad());
                    }
                    let n = match anchor.item() {
                        Item::Row(r) if rows => r.index,
                        Item::Column(c) if !rows => c.index,
                        _ => return Err(bad()),
                    };
                    if n == at {
                        n
                    } else {
                        n - u32::from(at < n) + u32::from(matches!(dest, NodePlacement::After(_)))
                    }
                },
                NodePlacement::End | NodePlacement::Into(..) => {
                    let original = crate::path::PathArg::from(Path::from_steps([parent.clone()]));
                    let (path, position) = match dest {
                        NodePlacement::Into(path, position) => (path, *position),
                        _ => (&original, None),
                    };
                    let parent = resolve::get(&nav, path)?;
                    if !matches!(parent.item(), Item::Sheet(_)) || parent.sheet_position() != sheet
                    {
                        return Err(bad());
                    }
                    match position {
                        Some(p) => u32::try_from(p.get()).map_err(|_| bad())?,
                        None => tail(&parent, rows)?.saturating_sub(1),
                    }
                },
            };
            edit.move_line(sheet, rows, at, to)
        } else {
            edit.delete_lines(sheet, rows, at, count)
        }
        .map_err(grid_error)?;
        if !changed {
            return Err(Error::new(
                Code::NotFound,
                "no worksheet records or references would move",
            ));
        }
        self.publish(edit, 1, budget).map(Some)
    }
}
