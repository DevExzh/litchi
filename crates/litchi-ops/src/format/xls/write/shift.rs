//! Address a rectangular XLS insertion or deletion from the original sheet.
use super::super::{feature_write, features, structure};
use super::{
    Item, Nav, Props, SemanticLimits, StepPatch, WriteCommit, Xls, add_cell,
    duplicate_cell_property,
};
use crate::{Code, Error, NewNode, Result, path::PathArg};
use litchi_core::{
    FileFormat, Position,
    selector::{Path, Predicate, Step},
};
use litchi_xls::sheet_features::{
    Area,
    edit::{CellShift, Error as Leaf},
};

fn area(parent: &Item<'_>) -> Option<Area> {
    match parent {
        Item::Cell(cell) => {
            let (r, c) = cell.at();
            Some(Area::cell(r as u16, c as u16))
        },
        Item::Range(range) => {
            let (a, b, c, d) = range.rect;
            Some(Area::new(a as u16, b as u16, c as u16, d as u16))
        },
        _ => None,
    }
}

fn invalid(code: Code, msg: &'static str) -> Error {
    Error::new(code, msg).with_format(FileFormat::Xls)
}

impl Xls {
    fn shift(
        &self,
        sheet: usize,
        area: Area,
        dir: CellShift,
        key: &str,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let count = (usize::from(area.last_row - area.first_row) + 1)
            * (usize::from(area.last_column - area.first_column) + 1);
        structure::admit(count, count * super::WRITE_ENTRY_OVERHEAD, limits)?;
        let edit = self.feature_edit(limits.max_snapshot_bytes())?;
        let native = edit.shift_cells(sheet, area, dir).map_err(|e| match e {
            Leaf::Records(litchi_xls::Error::UnsupportedFeature(reason)) => {
                Error::new(Code::UnsupportedProperty, reason)
                    .with_format(FileFormat::Xls)
                    .with_property_wire(key)
            },
            Leaf::Refused(reason) => {
                invalid(Code::UnsupportedProperty, reason.reason()).with_property_wire(key)
            },
            _ => feature_write::native(e),
        })?;
        self.publish_features(native, limits)
    }

    pub(crate) fn remove_shifted(
        &self,
        path: PathArg<'_>,
        up: bool,
        key: &str,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        self.finish(|| {
            self.admit_edit_for_write()?;
            let node = crate::path::resolve::get(&Nav::coordinates(self), &path)?;
            let rect = area(node.item()).ok_or_else(|| {
                invalid(
                    Code::UnsupportedCapability,
                    "shift requires a cell or range",
                )
            })?;
            let commit = self.shift(
                node.sheet_position(),
                rect,
                if up { CellShift::Up } else { CellShift::Left },
                key,
                limits,
            )?;
            if commit.before.same_snapshot(&commit.after) {
                return Err(nothing());
            }
            Ok(commit)
        })
    }
}

fn nothing() -> Error {
    invalid(
        Code::NotFound,
        "no worksheet records or references would move",
    )
}

pub(super) fn insert(
    file: &Xls,
    parent: &PathArg<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path<'static>)> {
    let mut shift = None;
    let mut address = None;
    let mut props = Props::new();
    for (k, v) in node.props().iter() {
        if k.eq_ignore_ascii_case("shift") {
            if shift.is_some() {
                return Err(duplicate_cell_property("shift"));
            }
            let dir = match v.as_text() {
                Some(v) if v.eq_ignore_ascii_case("down") => CellShift::Down,
                Some(v) if v.eq_ignore_ascii_case("right") => CellShift::Right,
                _ => {
                    return Err(invalid(Code::InvalidValue, "shift must be right or down")
                        .with_property_wire(k.as_str()));
                },
            };
            shift = Some((k.as_str(), dir));
        } else if k.eq_ignore_ascii_case("ref") || k.eq_ignore_ascii_case("address") {
            if address.is_some() {
                return Err(duplicate_cell_property("ref"));
            }
            address = Some(
                v.as_text()
                    .and_then(feature_write::parse_area)
                    .ok_or_else(|| {
                        invalid(Code::InvalidValue, "expected an A1 range inside A1:IV65536")
                            .with_property_wire(k.as_str())
                    })?,
            );
        } else {
            props.push(k.reborrow(), v.reborrow());
        }
    }
    let (key, dir) =
        shift.ok_or_else(|| invalid(Code::MissingProperty, "missing shift direction"))?;
    let target = crate::path::resolve::get(&Nav::coordinates(file), parent)?;
    let sheet = target.sheet_position();
    let rect = match (target.item(), address) {
        (Item::Sheet(s), Some(a)) if s.handle.is_grid() => a,
        (Item::Row(row), Some(a))
            if u32::from(a.first_row) == row.index && a.first_row == a.last_row =>
        {
            a
        },
        (item, addr) => area(item)
            .filter(|rect| addr.is_none_or(|a| a == *rect))
            .ok_or_else(|| {
                invalid(Code::InvalidArgument, "shift requires a cell or range")
                    .with_property_wire(key)
            })?,
    };
    let path = Path::from_steps([
        Step::new("sheet").with(Predicate::Index(Position::new(sheet))),
        Step::new(features::area_label(rect)),
    ]);
    if !props.is_empty() && rect != Area::cell(rect.first_row, rect.first_column) {
        return Err(invalid(
            Code::InvalidArgument,
            "add values or formatting only to a single shifted cell",
        )
        .with_property_wire(key));
    }
    let moved = file.shift(sheet, rect, dir, key, limits)?;
    let changed = !moved.before.same_snapshot(&moved.after);
    if props.is_empty() {
        return if changed {
            Ok((moved, path))
        } else {
            Err(nothing())
        };
    }
    let remaining = if changed {
        limits
            .max_snapshot_bytes()
            .saturating_sub(moved.snapshot_bytes)
    } else {
        limits.max_snapshot_bytes()
    };
    let (mut added, path) = add_cell(
        &moved.after,
        &PathArg::from(path),
        &NewNode::wire("cell").with_props(props)?,
        &limits.with_snapshot_budget(remaining),
    )?;
    if changed {
        added.before = moved.before;
        added.patch = StepPatch::Sequence(Box::new((moved.patch, added.patch)));
        added.snapshot_bytes += moved.snapshot_bytes;
    }
    Ok((added, path))
}
