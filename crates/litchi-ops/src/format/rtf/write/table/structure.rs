//! Translate table, row and cell additions into one native source edit.

use super::super::super::{Kind, node::Item};
use super::super::{
    LimitKind, NewNode, Node, Path, Placement, Position, Predicate, Props, RunTables, Step, marks,
    native_edit, publish_format,
};
use super::{
    Commit, Error, Result, Rtf, SemanticLimits, Target, bound, destination, invalid, spec,
};
use crate::Code;
use litchi_core::FileFormat;
use litchi_rtf::edit::TableChange;
use litchi_rtf::table::MAX_TABLE_CELLS_PER_ROW;

pub(in crate::format::rtf::write) fn kind(node: &NewNode<'_>) -> Option<Kind> {
    let name = node.kind_name();
    [
        (Kind::Table, "tbl"),
        (Kind::Row, "tr"),
        (Kind::Cell, "tc"),
        (Kind::Column, "col"),
    ]
    .into_iter()
    .find(|(kind, alias)| {
        super::super::name_eq(name, alias) || super::super::name_eq(name, kind.type_name())
    })
    .map(|(kind, _)| kind)
}

#[cold]
fn unsupported() -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "this property cannot seed the RTF table element",
    )
}

#[inline(never)]
pub(in crate::format::rtf::write) fn path(target: Target) -> Path<'static> {
    let step = |name, n| Step::new(name).with(Predicate::Index(Position::new(n)));
    match target {
        Target::Table(t) => Path::from_steps([Step::new("body"), step("tbl", t)]),
        Target::Row(t, r) => Path::from_steps([Step::new("body"), step("tbl", t), step("tr", r)]),
        Target::Cell(t, r, c) => Path::from_steps([
            Step::new("body"),
            step("tbl", t),
            step("tr", r),
            step("tc", c),
        ]),
    }
}

pub(in crate::format::rtf::write) fn columns(props: &Props<'_>, default: usize) -> Result<usize> {
    let mut cols = None;
    for (key, value) in props.as_slice().iter().rev() {
        let err = |e: Error| {
            e.with_property_wire(key.as_str().to_owned())
                .with_format(FileFormat::Rtf)
        };
        if !key.eq_ignore_ascii_case("cols") {
            return Err(err(unsupported()));
        }
        if cols.is_some() {
            continue;
        }
        let n = marks::integer(spec::ROW_PROPS, "cols", value).map_err(err)?;
        if !(1..=MAX_TABLE_CELLS_PER_ROW as i64).contains(&n) {
            return Err(err(invalid()));
        }
        cols = Some(n as usize);
    }
    Ok(cols.unwrap_or(default))
}

fn missing(key: &'static str) -> Error {
    Error::new(
        Code::MissingProperty,
        "a new RTF table needs its dimensions or data",
    )
    .with_property_wire(key)
}

struct Seed<'a> {
    position: litchi_rtf::edit::TableFormat,
    rows: usize,
    widths: Vec<u16>,
    data: Vec<Vec<&'a str>>,
    borders: [Option<litchi_rtf::Border>; 6],
}

impl Seed<'_> {
    fn change(&self) -> TableChange<'_> {
        TableChange::Append(self.rows, &self.widths, &self.data, &self.borders)
    }
}

fn table(
    file: &Rtf,
    at: Option<usize>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<litchi_rtf::edit::Commit> {
    let mut resources = RunTables::new(&file.0.package);
    let seed = seed(file, props, limits, &mut resources)?;
    Ok(resources.commit(native_edit(file, limits)?, |edit| {
        if let Some(index) = at {
            return edit.commit_body_change(
                Position::new(index),
                &litchi_rtf::edit::BodyChange::Table(seed.change(), &seed.position),
            );
        }
        edit.commit_table_with_position(
            seed.change(),
            seed.position.alignment,
            seed.position.indent,
        )
    })?)
}

pub(in crate::format::rtf::write) fn stage(
    file: &Rtf,
    props: &Props<'_>,
    limits: &SemanticLimits,
    resources: &mut RunTables,
    tables: &mut litchi_rtf::edit::BodyTables,
    after: usize,
) -> Result<Option<usize>> {
    resources.try_stage(|resources| {
        // Keep a refused key on the joined path so a warning can retry
        // this table before the next paragraph is materialized.
        let seed =
            seed(file, props, limits, resources).map_err(|e| e.with_format(FileFormat::Rtf))?;
        Ok(Some(tables.push_with_position(
            &native_edit(file, limits)?,
            after,
            seed.change(),
            seed.position.alignment,
            seed.position.indent,
        )?))
    })
}

fn seed<'a>(
    file: &Rtf,
    props: &'a Props<'_>,
    limits: &SemanticLimits,
    resources: &mut RunTables,
) -> Result<Seed<'a>> {
    let mut position = litchi_rtf::edit::TableFormat::default();
    let mut rows = None;
    let mut cols = None;
    let mut data = Vec::new();
    let mut widths = Vec::new();
    let mut borders = [None; 6];
    let mut seen = 0u32;
    for (key, value) in props.as_slice().iter().rev() {
        let mut parse = || {
            let (index, entry) = spec::TABLE_PROPS
                .iter()
                .enumerate()
                .find(|(_, p)| p.access.add && key.eq_ignore_ascii_case(p.name))
                .ok_or_else(unsupported)?;
            if seen & (1 << index) != 0 {
                if matches!(index, 2 | 3) {
                    return Err(unsupported());
                }
                return Ok(());
            }
            seen |= 1 << index;
            let text = || value.as_text().ok_or_else(invalid);
            match index {
                0 | 1 => {
                    let n = marks::integer(spec::TABLE_PROPS, entry.name, value)?;
                    if n <= 0
                        || n > if index == 0 {
                            65_536
                        } else {
                            MAX_TABLE_CELLS_PER_ROW as i64
                        }
                    {
                        return Err(invalid());
                    }
                    if index == 0 {
                        rows = Some(n as usize);
                    } else {
                        cols = Some(n as usize);
                    }
                },
                2 | 3 => value.with_coerced(entry.ty, |v| {
                    super::assign(
                        file,
                        &mut position,
                        &[Target::Table(0)],
                        index,
                        v.ok_or_else(invalid)?,
                    )
                })?,
                5 => {
                    for width in text()?.split(',') {
                        if widths.len() >= MAX_TABLE_CELLS_PER_ROW {
                            return Err(invalid());
                        }
                        widths.push(super::width(width)?);
                    }
                    if widths.iter().copied().map(u32::from).sum::<u32>() > 31_680 {
                        return Err(unsupported());
                    }
                },
                8..=14 => {
                    let b = super::border(file, text()?, Some(resources))?;
                    if index == 8 {
                        for side in &mut borders {
                            side.get_or_insert(b);
                        }
                    } else {
                        *borders.get_mut(index - 9).ok_or_else(invalid)? = Some(b);
                    }
                },
                15 => {
                    let text = text()?;
                    if text
                        .chars()
                        .any(|c| c.is_control() && !matches!(c, '\n' | '\t'))
                    {
                        return Err(invalid());
                    }
                    bound(
                        LimitKind::StagedBytes,
                        text.len(),
                        limits.max_staged_bytes(),
                    )?;
                    let mut staged = text.len();
                    for line in text.split(';') {
                        if data.len() >= 65_536 {
                            return Err(invalid());
                        }
                        let cells: Vec<_> =
                            line.split(',').take(MAX_TABLE_CELLS_PER_ROW + 1).collect();
                        if cells.len() > MAX_TABLE_CELLS_PER_ROW {
                            return Err(invalid());
                        }
                        staged = staged.saturating_add(cells.len() * 48);
                        bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
                        data.push(cells);
                    }
                },
                _ => return Err(unsupported()),
            }
            Ok(())
        };
        parse().map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
    }
    let conflict = |key: &'static str| {
        let name = props
            .as_slice()
            .iter()
            .rev()
            .find(|(k, _)| k.eq_ignore_ascii_case(key))
            .map_or(key, |(k, _)| k.as_str());
        Error::new(
            Code::UnsupportedProperty,
            "RTF table dimensions, widths and data disagree",
        )
        .with_property_wire(name.to_owned())
    };
    let n = data.iter().map(Vec::len).max();
    if rows.is_some_and(|r| r < data.len()) {
        return Err(conflict("rows"));
    }
    if cols.is_some_and(|c| n.is_some_and(|n| n > c)) {
        return Err(conflict("cols"));
    }
    if !widths.is_empty() && n.is_some_and(|n| n > widths.len()) {
        return Err(conflict("colWidths"));
    }
    let cols = cols
        .or_else(|| (!widths.is_empty()).then_some(widths.len()))
        .or(n)
        .ok_or_else(|| missing("cols"))?;
    if !widths.is_empty() && widths.len() != cols {
        return Err(conflict("colWidths"));
    }
    let rows = rows
        .or_else(|| (!data.is_empty()).then_some(data.len()))
        .ok_or_else(|| missing("rows"))?;
    if widths.is_empty() {
        widths.resize(cols, 8640 / cols as u16);
    }
    if position.indent.is_some()
        && litchi_rtf::edit::TableFormat::added_left_edge(
            position.alignment,
            position.indent,
            widths.iter().map(|&n| i32::from(n)).sum(),
        )
        .is_none()
    {
        return Err(conflict("indent"));
    }
    bound(
        LimitKind::StagedBytes,
        rows.saturating_mul(cols).saturating_mul(48),
        limits.max_staged_bytes(),
    )?;
    Ok(Seed {
        position,
        rows,
        widths,
        data,
        borders,
    })
}

fn cell<'a>(props: &'a Props<'_>, right: i32) -> Result<(&'a str, u16)> {
    let space = 31680i32.saturating_sub(right).clamp(0, 31680) as u16;
    let mut width = None;
    let mut text = None;
    for (key, value) in props.as_slice().iter().rev() {
        let err = |e: Error| e.with_property_wire(key.as_str().to_owned());
        if key.eq_ignore_ascii_case("text") && text.is_none() {
            text = Some(
                value
                    .as_text()
                    .filter(|s| {
                        !s.chars()
                            .any(|c| c.is_control() && !matches!(c, '\t' | '\n'))
                    })
                    .ok_or_else(|| err(invalid()))?,
            );
        } else if key.eq_ignore_ascii_case("width") && width.is_none() {
            let raw = value.to_string();
            let s = raw.trim();
            if s.eq_ignore_ascii_case("nil")
                || s.eq_ignore_ascii_case("auto")
                || s.strip_suffix('%')
                    .is_some_and(|v| v.parse::<f64>().is_ok_and(|n| (0.0..=100.).contains(&n)))
            {
                return Err(err(unsupported()));
            }
            let n = super::width(s.strip_suffix("dxa").unwrap_or(s)).map_err(err)?;
            if n > space {
                return Err(err(unsupported()));
            }
            width = Some(n);
        } else if !key.eq_ignore_ascii_case("text") && !key.eq_ignore_ascii_case("width") {
            return Err(err(unsupported()));
        }
    }
    Ok((text.unwrap_or_default(), width.unwrap_or(1440.min(space))))
}

pub(in crate::format::rtf::write) fn add(
    file: &Rtf,
    parent: &Node<'_>,
    kind: Kind,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let placement = node.placement();
    let end = matches!(placement, None | Some(Placement::End));
    let props = node.props();
    let (native, target) = match (kind, parent.item) {
        (Kind::Table, Item::Bare) if parent.element_kind() == Kind::Body => {
            let place = super::super::body::place(file, placement, None)?;
            let at = (place.index
                < file.package().paragraph_count() + file.package().tables().len())
            .then_some(place.index);
            (table(file, at, props, limits)?, Target::Table(place.table))
        },
        (Kind::Row, Item::Table { table, value }) => {
            let count = value.row_count();
            let at = match placement {
                None | Some(Placement::End) => count,
                Some(Placement::Start) => 0,
                Some(Placement::Position(p)) => p.get(),
                Some(Placement::After(p) | Placement::Before(p)) => {
                    let sibling = super::super::resolve_exact(file, p)?;
                    let Item::Row { table: t, row, .. } = sibling.item else {
                        return Err(invalid());
                    };
                    if t != table {
                        return Err(invalid());
                    }
                    row + usize::from(matches!(placement, Some(Placement::After(_))))
                },
                Some(Placement::Into(..)) => return Err(invalid()),
            };
            if at > count {
                return Err(Error::new(
                    Code::OutOfRange,
                    "RTF row index exceeds table size",
                ));
            }
            let n = columns(props, value.rows().last().map_or(1, |r| r.cell_count()))?;
            (
                native_edit(file, limits)?.commit_table_change(TableChange::Rows(
                    table,
                    at,
                    &[n],
                ))?,
                Target::Row(table, at),
            )
        },
        (Kind::Cell, Item::Row { table, row, value })
            if !end
                || value
                    .cells()
                    .iter()
                    .any(|c| c.merge() != Default::default()) =>
        {
            return insert(
                file,
                table,
                Some(row),
                std::slice::from_ref(value),
                node,
                limits,
            );
        },
        (Kind::Column, Item::Table { table, value }) => {
            return insert(file, table, None, value.rows(), node, limits);
        },
        (Kind::Cell, Item::Row { table, row, value }) if end => {
            let right = value
                .cells()
                .last()
                .and_then(|c| c.right_boundary())
                .unwrap_or(0);
            let (text, width) = cell(props, right)?;
            bound(
                LimitKind::StagedBytes,
                text.len(),
                limits.max_staged_bytes(),
            )?;
            (
                native_edit(file, limits)?
                    .commit_table_change(TableChange::Cell(table, row, text, width))?,
                Target::Cell(table, row, value.cell_count()),
            )
        },
        _ => {
            return Err(Error::new(
                Code::UnsupportedType,
                "append an RTF table under the body, a row under a table or a cell under a row",
            ));
        },
    };
    Ok((publish_format(file, native, limits)?, path(target)))
}

fn column_count(rows: &[litchi_rtf::Row<'_>], limits: &SemanticLimits) -> Result<usize> {
    bound(
        LimitKind::ExpandedTargets,
        rows.len(),
        limits.max_expanded_targets(),
    )?;
    let n = rows.first().ok_or_else(invalid)?.cell_count();
    if rows.iter().any(|row| row.cell_count() != n) {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "these RTF rows have different cell counts. Edit each row separately",
        ));
    }
    Ok(n)
}

fn place(
    file: &Rtf,
    table: usize,
    row: Option<usize>,
    at: Option<&Placement<'_>>,
    count: usize,
    from: Option<usize>,
) -> Result<usize> {
    let last = count.saturating_sub(usize::from(from.is_some()));
    let wrong = || {
        Error::new(
            Code::UnsupportedType,
            "choose a sibling RTF cell or column as the anchor",
        )
    };
    let pos = match at {
        None | Some(Placement::End) => last,
        Some(Placement::Start) => 0,
        Some(Placement::Position(n)) => n.get(),
        Some(Placement::Before(p) | Placement::After(p)) => {
            let i = match super::super::resolve_exact(file, p)?.item {
                Item::Cell {
                    table: t,
                    row: r,
                    cell,
                    ..
                } if table == t && row == Some(r) => cell,
                Item::Column(t, c) if table == t && row.is_none() => c,
                _ => return Err(wrong()),
            };
            let n = i + usize::from(matches!(at, Some(Placement::After(_))));
            n - usize::from(from.is_some_and(|c| c < n))
        },
        Some(Placement::Into(p, n)) => {
            if from.is_none()
                || !matches!(super::super::resolve_exact(file,p)?.item,Item::Table{table:t,..} if t==table)
            {
                return Err(wrong());
            }
            n.map_or(last, Position::get)
        },
    };
    if pos > last {
        return Err(Error::new(
            Code::OutOfRange,
            format!("RTF cell or column index {pos} is outside the allowed range 0 to {last}"),
        ));
    }
    Ok(pos)
}

fn insert(
    file: &Rtf,
    t: usize,
    r: Option<usize>,
    rows: &[litchi_rtf::Row<'_>],
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let n = column_count(rows, limits)?;
    let at = place(file, t, r, node.placement(), n, None)?;
    let right = rows
        .iter()
        .filter_map(|row| {
            let end = row.cells().last()?.right_boundary()?;
            Some(end.saturating_sub(row.geometry().left_edge_twips().unwrap_or(0).min(0)))
        })
        .max()
        .unwrap_or(0);
    for key in ["width", "text"] {
        if let Some((name, _)) = node
            .props()
            .iter()
            .filter(|(k, _)| k.eq_ignore_ascii_case(key))
            .nth(1)
        {
            return Err(
                Error::new(Code::InvalidValue, "duplicate RTF cell property")
                    .with_property_wire(name.as_str()),
            );
        }
    }
    let (text, width) = cell(node.props(), right)?;
    if !text.is_empty()
        && rows.iter().any(|row| {
            row.cells().get(at).is_some_and(|c| {
                c.merge().horizontal == Some(litchi_rtf::TableCellMergeRole::Continuation)
            })
        })
    {
        let name = node
            .props()
            .iter()
            .find(|(k, _)| k.eq_ignore_ascii_case("text"))
            .ok_or_else(invalid)?
            .0;
        return Err(super::super::appearance::unsupported(
            name.as_str(),
            "an inserted cell inside a horizontal merge must be empty. Insert before or after the merge to supply text",
        ));
    }
    bound(
        LimitKind::StagedBytes,
        text.len().saturating_mul(rows.len()),
        limits.max_staged_bytes(),
    )?;
    let native = native_edit(file, limits)?
        .commit_table_change(TableChange::InsertCell(t, r, at, text, width))?;
    let added = if let Some(row) = r {
        path(Target::Cell(t, row, at))
    } else {
        Path::from_steps([
            Step::new("body"),
            Step::new("tbl").with(Predicate::Index(Position::new(t))),
            Step::new("col").with(Predicate::Index(Position::new(at))),
        ])
    };
    Ok((publish_format(file, native, limits)?, added))
}

pub(in crate::format::rtf::write) fn move_column(
    file: &Rtf,
    t: usize,
    from: usize,
    placement: &Placement<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let n = column_count(file.package().tables()[t].rows(), limits)?;
    let to = place(file, t, None, Some(placement), n, Some(from))?;
    let edit = native_edit(file, limits)?;
    let native = if from == to {
        edit.commit()?
    } else {
        edit.commit_table_change(TableChange::MoveColumn(t, from, to))?
    };
    publish_format(file, native, limits)
}

pub(in crate::format::rtf::write) fn remove(
    file: &Rtf,
    selection: &[destination::Target],
    limits: &SemanticLimits,
) -> Result<Commit> {
    let cell = match selection {
        [destination::Target::Column(t, c)] => Some((*t, None, *c)),
        [destination::Target::Grid(Target::Cell(t, r, c))] => Some((*t, Some(*r), *c)),
        _ => None,
    };
    if let Some((t, r, c)) = cell {
        if r.is_none() {
            column_count(file.package().tables()[t].rows(), limits)?;
        }
        let native =
            native_edit(file, limits)?.commit_table_change(TableChange::DeleteCell(t, r, c))?;
        return publish_format(file, native, limits);
    }
    let mut targets = Vec::new();
    for &item in selection {
        let destination::Target::Grid(target @ (Target::Table(_) | Target::Row(..))) = item else {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "select a single RTF cell or column, or select whole tables or rows",
            )
            .with_format(FileFormat::Rtf));
        };
        targets.push(target);
    }
    // The mutation resolver already orders and deduplicates Grid targets.
    let native = native_edit(file, limits)?.commit_table_change(TableChange::Remove(&targets))?;
    publish_format(file, native, limits)
}

impl<'f> Node<'f> {
    pub(crate) fn replay_table(
        &self,
    ) -> Option<(&'f litchi_rtf::table::Table<'f>, usize, usize, bool)> {
        match self.item {
            Item::Table { value, table } => {
                let package = &self.doc.0.package;
                let (position, loss) = package.table_replay_position(table)?;
                Some((value, package.body().len(), position, loss))
            },
            _ => None,
        }
    }

    pub(crate) fn table_border(&self, side: &litchi_rtf::Border) -> Option<String> {
        super::super::super::paragraph::border_text(self.doc, side)
    }
}
