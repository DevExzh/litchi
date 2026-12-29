//! `add` of an XLSX worksheet cell and of a rich-text run.
//!
//! As OfficeCLI's `AddCell`, the parent picks the cell:
//!
//! - a sheet (`/Sheet1`): `ref` (alias `address`) names the cell, else the
//!   first empty cell of row 1;
//! - a row (`/Sheet1/row[5]`): `ref`, else the row's first empty cell;
//! - a cell (`/Sheet1/B2`): that cell.
//!
//! The other properties are the cell `set` properties (`value`, `formula`,
//! `type`, `runs` and the formatting keys), written through the ordinary
//! cell write in one native edit. Unlike OfficeCLI, `add` never overwrites:
//! a cell that already holds a value or formula is refused, and `set`
//! changes it. A `ref` that disagrees with a cell or row parent is refused
//! instead of warned about.

use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_xlsx::Address;

use super::node::{Grid, Item, Node, Sheet, SheetHandle};
use super::write::{Commit, array};
use super::{Nav, Xlsx};
use crate::error::{Code, Error, Result};
use crate::format::workbook::cell_add::{self, cell_path};
use crate::new_node::NewNode;
use crate::placement::Placement;
use crate::target::IntoTarget;
use crate::transaction::SemanticLimits;

/// The XLSX grid's last column, zero-based (`XFD`).
const LAST_COLUMN: u32 = (1 << 14) - 1;

impl Xlsx {
    /// Add one cell under `parent`.
    pub(super) fn add_cell(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let sheet = parent.sheet_position();
        let array = array::key(node.props()).is_some();
        let parent_area = parent
            .write_range_target()
            .filter(|_| array)
            .map(|(_, a)| a);
        let (area, props) = if array {
            cell_add::validate_placement(FileFormat::Xlsx, node)?;
            if !matches!(node.placement(), None | Some(Placement::End)) {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "place an array with a cell path or ref",
                )
                .with_format(FileFormat::Xlsx));
            }
            array::split(node.props())?
        } else {
            let (at, props) = cell_add::split_ref(FileFormat::Xlsx, node)?;
            (at.map(litchi_xlsx::Rect::single), props)
        };
        if parent_area.is_some() && area.is_some() && parent_area != area {
            return Err(super::write::invalid_property(
                "ref",
                "array reference disagrees with its parent",
            ));
        }
        let area = area.or(parent_area);
        let reference = area.map(|a| a.start());
        let from_parent = match parent.item() {
            Item::Cell(_) => parent.write_cell_target().map(|(_, at)| at),
            Item::Sheet(_) | Item::Row(_) => None,
            Item::Range(_) if array => reference,
            _ => {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "an XLSX cell is added under a sheet, a row or a cell",
                )
                .with_format(FileFormat::Xlsx));
            },
        };
        let row = match parent.item() {
            Item::Row(row) => Some(row.index),
            _ => None,
        };
        let at = match cell_add::resolve(FileFormat::Xlsx, reference, from_parent, row)? {
            Some(at) => at,
            None => first_empty(parent, row.unwrap_or(0))?,
        };
        if props.is_empty() {
            return Err(Error::new(
                Code::MissingProperty,
                "a cell add needs a value, a formula, runs or formatting",
            )
            .with_property_wire("value")
            .with_format(FileFormat::Xlsx));
        }
        if let Some(area) = area.filter(|r| *r != litchi_xlsx::Rect::single(at)) {
            let grid = parent_grid(parent)?;
            if grid.cells(area)?.any(|(_, c)| super::node::has_content(c)) {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "the array would overwrite occupied cells",
                ));
            }
            let route = array::path(sheet, area);
            let commit = self.set_with_limits(route.as_str().into_target()?, props, limits)?;
            return Ok((commit, cell_path(sheet, at)));
        }
        if occupied(parent, at)? {
            return Err(Error::new(
                Code::InvalidArgument,
                "the cell already holds a value; add never overwrites it",
            )
            .with_format(FileFormat::Xlsx)
            .with_suggestion("set the cell's properties instead"));
        }
        let path = cell_path(sheet, at);
        let commit = self.set_with_limits(path.clone().into_target()?, props, limits)?;
        Ok((commit, path))
    }

    /// Add one run under the cell `parent`.
    pub(super) fn add_run_node(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let index = match node.placement() {
            None | Some(Placement::End) => None,
            Some(Placement::Start) => Some(0),
            Some(Placement::Position(position)) => Some(position.get()),
            Some(Placement::Before(path) | Placement::After(path)) => {
                let anchor = crate::path::resolve::get(&Nav::new(self), path)?;
                let Item::Run(run) = anchor.item() else {
                    return Err(Error::new(
                        Code::UnsupportedType,
                        "a run is placed before or after another run of the cell",
                    )
                    .with_format(FileFormat::Xlsx));
                };
                let index = run.index as usize;
                Some(if matches!(node.placement(), Some(Placement::After(_))) {
                    index + 1
                } else {
                    index
                })
            },
            Some(Placement::Into(..)) => {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "a run is added under its cell path, not into another parent",
                )
                .with_format(FileFormat::Xlsx));
            },
        };
        let (commit, placed) = self.add_run(parent, node.props(), index, limits)?;
        let Some((sheet, at)) = parent.write_cell_target() else {
            return Err(Error::new(Code::InternalError, "a run parent is a cell"));
        };
        let mut path = cell_path(sheet, at);
        path.push(Step::new("run").with(Predicate::Index(Position::new(placed))))
            .map_err(|error| Error::new(Code::InvalidPath, error.to_string()))?;
        Ok((commit, path))
    }
}

/// The first column without a record or an array owner.
fn first_empty(parent: &Node<'_>, row: u32) -> Result<Address> {
    let grid = parent_grid(parent)?;
    for column in 0..=LAST_COLUMN {
        let at = Address::at(row, column).map_err(super::children::coordinate)?;
        if grid.record(at)?.is_none() && grid.array_at(at)?.is_none() {
            return Ok(at);
        }
    }
    Err(Error::new(Code::OutOfRange, "the row has no empty cell").with_format(FileFormat::Xlsx))
}

/// Whether the cell at `at` holds a value or formula.
fn occupied(parent: &Node<'_>, at: Address) -> Result<bool> {
    let grid = parent_grid(parent)?;
    Ok(grid.record(at)?.is_some_and(super::node::has_content))
}

/// The grid of the parent's worksheet.
fn parent_grid(parent: &Node<'_>) -> Result<Grid> {
    Ok(match parent.item() {
        Item::Sheet(sheet) => sheet.grid()?.clone(),
        Item::Row(row) => row.grid.clone(),
        _ => {
            let file = parent.file();
            let position = parent.sheet_position();
            let handle = SheetHandle::at(file, position)?.ok_or_else(|| {
                Error::new(
                    Code::OutOfRange,
                    "the XLSX worksheet position is out of range",
                )
                .with_format(FileFormat::Xlsx)
            })?;
            Sheet::new(file, position, handle).grid()?.clone()
        },
    })
}

impl Node<'_> {
    pub(crate) fn array_retry(
        &self,
        item: &mut crate::BatchItem<'_>,
    ) -> Result<Option<(String, Path<'static>)>> {
        let Some(props) = &mut item.props else {
            return Ok(None);
        };
        if item.kind.is_none()
            && self.write_cell_target().is_none()
            && self.write_range_target().is_none()
        {
            return Ok(None);
        }
        let (reference, _) = array::split(props)?;
        let Some(area) = reference.or_else(|| self.write_range_target().map(|(_, area)| area))
        else {
            return Ok(None);
        };
        let sheet = self.sheet_position();
        props.retain(&mut |k, _| {
            !k.eq_ignore_ascii_case("ref") && !k.eq_ignore_ascii_case("address")
        });
        Ok(Some((
            array::path(sheet, area),
            cell_path(sheet, area.start()),
        )))
    }
}
