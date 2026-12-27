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

fn plan<'a>(node: &'a NewNode<'_>, rows: bool) -> Result<(Option<u32>, Line, Option<&'a str>)> {
    let table = if rows {
        &spec::ROW_WRITE_TABLE
    } else {
        &COLUMN_WRITE_TABLE
    };
    let mut seen = [false; 3];
    let mut line = Line::default();
    let mut position = None;
    let mut name = None;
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
            name = Some(k);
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
    if let Some(key) = name
        && position != at
    {
        return Err(Error::new(
            Code::InvalidArgument,
            "column name conflicts with insertion index",
        )
        .with_property_wire(key));
    }
    if at.is_some_and(|at| at >= if rows { ROWS } else { COLUMNS }) {
        return Err(outside());
    }
    Ok((at, line, name))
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
        let (at, line, name) = plan(node, rows)?;
        let at = match at {
            Some(i) => i,
            None => tail(parent, rows)?,
        };
        let sheet = parent.sheet_position();
        let key = name.filter(|_| matches!(node.placement(), None | Some(NodePlacement::End)));
        let commit = self.insert_lines(sheet, rows, at, &[line], limits, key)?;
        Ok((commit, path(sheet, rows, at)))
    }

    /// Give the formulas whose results the edit changes their new results.
    /// The others keep theirs, whether or not they can be calculated here.
    ///
    /// The engine must first calculate the result that such a formula had
    /// before the edit. If it does not, it would not give the result that
    /// Excel gives after the edit either.
    fn settle(&self, edit: &mut Edit, added: bool) -> Result<()> {
        let outdated = edit.outdated_results();
        if outdated.is_empty() {
            return Ok(());
        }
        #[cfg(feature = "eval")]
        let results = {
            use crate::calc::Trust;
            // Excel itself does not rely on the results of marked formulas.
            let mut known: Vec<_> = outdated.iter().filter(|v| !v.is_marked).collect();
            known.sort_unstable_by_key(|v| v.former);
            let cells: Vec<_> = known.iter().map(|v| v.former).collect();
            let trust = crate::calc::compare(&crate::File::Xlsb(self.clone()), &cells)?;
            let mut pairs = known.iter().zip(trust);
            if let Some((v, trust)) = pairs.find(|(_, trust)| *trust != Trust::Agrees) {
                return Err(grid_error(edit.result_error(**v, trust == Trust::Differs)));
            }
            let cells: Vec<_> = outdated.iter().map(|v| v.cell).collect();
            let preview = self.adopt_package(edit.preview().map_err(grid_error)?)?;
            crate::calc::results(&crate::File::Xlsb(preview), &cells, added)?
                .iter()
                .map(|value| value.as_ref().and_then(write::refresh::cache_value))
                .collect::<Vec<_>>()
        };
        #[cfg(not(feature = "eval"))]
        let results = {
            let _ = added;
            vec![None; outdated.len()]
        };
        edit.store_results(&results).map_err(grid_error)
    }

    fn insert_lines(
        &self,
        sheet: usize,
        rows: bool,
        at: u32,
        lines: &[Line],
        limits: &SemanticLimits,
        key: Option<&str>,
    ) -> Result<Commit> {
        write::check_remove_limits(lines.iter().map(|v| v.cells.max(1) as usize).sum(), limits)?;
        let budget = limits.max_snapshot_bytes();
        let editor = self.editor_for_write()?;
        let mut edit = Edit::open(&editor, budget)?;
        edit.insert_lines(sheet, rows, at, lines).map_err(|err| {
            if let Some(key) = key
                && let litchi_xlsb::package::PackageError::GridDependency {
                    placement: true,
                    reason,
                } = err
            {
                return super::error(Code::UnsupportedProperty, String::from(reason))
                    .with_property_wire(key);
            }
            grid_error(err)
        })?;
        self.settle(&mut edit, true)?;
        self.publish(edit, lines.len(), budget)
    }
}

/// Positions in a single native edit either advance by one or repeat
/// the first index. An append run has no explicit position.
#[derive(Default)]
pub(crate) struct Insertions {
    rows: bool,
    start: Option<u32>,
    reverse: bool,
    cells: usize,
    lines: Vec<Line>,
}

impl Insertions {
    pub(crate) fn push(&mut self, item: &crate::BatchItem<'_>, limits: &SemanticLimits) -> bool {
        let Ok(crate::batch::BatchOp::Add { node, .. }) = crate::batch::BatchOp::try_from(item)
        else {
            return false;
        };
        let rows = node.kind_name().eq_ignore_ascii_case("row");
        let Ok((n, line, _)) = plan(&node, rows) else {
            return false;
        };
        let cells = self.cells.saturating_add(line.cells.max(1) as usize);
        if write::check_remove_limits(cells, limits).is_err() {
            return false;
        }
        let len = self.lines.len();
        if len == 0 {
            self.start = n;
            self.rows = rows;
        } else {
            let reverse = if len == 1 {
                n.is_some() && n == self.start
            } else {
                self.reverse
            };
            let next = self.start.map(|at| at.saturating_add(len as u32));
            if n != if reverse { self.start } else { next }
                || next.is_some_and(|p| p >= if rows { ROWS } else { COLUMNS })
            {
                return false;
            }
            self.reverse = reverse;
        }
        self.cells = cells;
        self.lines.push(line);
        true
    }
}

impl Xlsb {
    pub(crate) fn insert_group(
        &self,
        first: &crate::BatchItem<'_>,
        run: &mut Insertions,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Vec<Path<'static>>)> {
        self.admit_edit()?;
        let bad = || Error::new(Code::UnsupportedType, "select a worksheet");
        let crate::batch::BatchOp::Add { parent, .. } = crate::batch::BatchOp::try_from(first)?
        else {
            return Err(bad());
        };
        let parent = resolve::get(&Nav::new(self), &parent)?;
        if !matches!(parent.item(), Item::Sheet(_)) {
            return Err(bad());
        }
        let start = match run.start {
            Some(n) => n,
            None => tail(&parent, run.rows)?,
        };
        let sheet = parent.sheet_position();
        if run.reverse {
            run.lines.reverse();
        }
        let len = run.lines.len();
        let stage = |n| {
            let lines = if run.reverse {
                &run.lines[len - n..]
            } else {
                &run.lines[..n]
            };
            self.insert_lines(sheet, run.rows, start, lines, limits, None)
        };
        // A stored cell can reach the grid edge before the run ends. Find
        // the last editable prefix before falling back to single commands.
        let (commit, accepted) = match stage(len) {
            Ok(commit) => (commit, len),
            Err(error) => {
                let (mut low, mut high) = (1, len);
                let mut best = None;
                while low + 1 < high {
                    let mid = low + (high - low) / 2;
                    if let Ok(commit) = stage(mid) {
                        best = Some(commit);
                        low = mid;
                    } else {
                        high = mid;
                    }
                }
                (best.ok_or(error)?, low)
            },
        };
        let paths = (0..accepted as u32)
            .map(|i| path(sheet, run.rows, if run.reverse { start } else { start + i }))
            .collect();
        Ok((commit, paths))
    }
}

#[cold]
#[inline(never)]
fn bad() -> Error {
    Error::new(
        Code::UnsupportedCapability,
        "select a row or column on the same worksheet",
    )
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
        self.settle(&mut edit, false)?;
        self.publish(edit, 1, budget).map(Some)
    }
}
