//! Immutable XLSB merged-range writes.
//!
//! `merge` on a range merges exactly that range (`true`), removes exactly
//! that merge (`false` or null) or removes every merge inside it (`sweep`).
//! On a cell, `false` removes the merge that starts there. A list of A1
//! ranges merges each of them, on the sheet of a cell or worksheet target.
//! Every change stages in one native structural edit, which rewrites only
//! the worksheet's `BrtMergeCell` block. Cell records are not changed. A
//! range overlapping a different merge is refused, so a caller cannot merge
//! across, or remove, a merge it did not name. So is a new merge that touches
//! a table, because Excel cannot open such a file. Other properties of the same
//! assignment are applied before the merges, as one commit with them.

use std::collections::HashSet;

use litchi_core::FileFormat;
use litchi_xlsb::cell_values::structure::Edit;
use litchi_xlsb::merged_cells::MergedCell;
use litchi_xlsb::sheet::Rect;

use super::Nav;
use super::Xlsb;
use super::node::{Item, Node};
use super::spec::MERGE_WRITE_TABLE;
use super::write::{Commit, NativeStructureOptions, native_error, package_from_editor};
use crate::error::{Code, Error, Result};
use crate::format::workbook::merge_value::{MergeMode, RANGE_MISMATCH, SINGLE_CELL, invalid};
use crate::props::Props;
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Family {
    Range,
    Cell,
    Sheet,
}

/// The selected elements: complete-catalog sheet positions with the cells of
/// each element, in document order.
struct Targets {
    family: Family,
    areas: Vec<(usize, Rect)>,
}

/// The merge route: `Ok(None)` when no `merge` property is supplied, so
/// another write family admits the request.
pub(super) fn set_merges_with_limits(
    file: &Xlsb,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Option<Commit>> {
    let mut mode = None;
    let mut rest = Props::new();
    for (key, value) in props.iter() {
        let Some((_, entry)) = MERGE_WRITE_TABLE.lookup(key.as_str()) else {
            rest.push(key.reborrow(), value.reborrow());
            continue;
        };
        if mode.is_some() {
            return Err(super::write::cell::duplicate_cell_property("merge"));
        }
        let entry = *entry;
        entry
            .prepare(Operation::Set, value, |_, value| {
                mode = Some(MergeMode::of(value, FileFormat::Xlsb, limits)?);
                Ok(())
            })
            .map_err(|error| {
                error
                    .with_format(FileFormat::Xlsb)
                    .with_property_wire(key.as_str().to_owned())
            })?;
    }
    let Some(mode) = mode else {
        return Ok(None);
    };
    let targets = resolve(file, target, limits)?;
    check(&targets, &mode)?;
    if rest.iter().any(|(key, _)| {
        ["value", "text", "formula", "runs"]
            .iter()
            .any(|name| key.eq_ignore_ascii_case(name))
    }) {
        check_covered(&targets, &mode)?;
    }
    let (middle, prior) = file.apply_other_properties(target, &rest, limits)?;

    let package = package_from_editor(middle.editor_for_write()?);
    let native_limits = litchi_xlsb::cell_values::TransferLimits::new(
        limits.max_snapshot_bytes(),
        limits.max_expanded_targets().saturating_mul(2),
        1,
        limits.max_snapshot_bytes(),
    );
    let mut edit = package
        .edit_with_options(NativeStructureOptions::new().transfer_limits(native_limits))
        .map_err(native_error)?;
    for areas in targets.areas.chunk_by(|left, right| left.0 == right.0) {
        change(&mut edit, areas, &mode, targets.family)?;
    }
    let native = edit.commit().map_err(native_error)?;
    let last = Commit::from_native(&middle, native, limits.max_snapshot_bytes())?;
    file.combine(prior, last, limits).map(Some)
}

/// Apply `mode` to the selected elements of one sheet.
fn change(
    edit: &mut Edit,
    areas: &[(usize, Rect)],
    mode: &MergeMode,
    family: Family,
) -> Result<()> {
    let absent = || {
        Error::new(Code::PathNotFound, "the selected XLSB tab is absent")
            .with_format(FileFormat::Xlsb)
    };
    let Some(&(sheet, area)) = areas.first() else {
        return Ok(());
    };
    if family == Family::Range && !matches!(mode, MergeMode::Sweep) {
        let staged = if mode.adds() {
            edit.merge_cells(sheet, native_range(area))
        } else {
            edit.unmerge_cells(sheet, native_range(area))
        };
        return staged.map_err(merge_error)?.map(|_| ()).ok_or_else(absent);
    }
    let mut ranges = edit
        .merged_ranges(sheet)
        .map_err(merge_error)?
        .ok_or_else(absent)?;
    let before = ranges.len();
    match mode {
        MergeMode::Explicit(list) => {
            let held: HashSet<Rect> = ranges.iter().filter_map(rect).collect();
            for range in list {
                if !held.contains(range) {
                    ranges.push(native_range(*range));
                }
            }
        },
        MergeMode::Sweep => ranges.retain(|range| {
            let inside = native_range(area);
            range.row_first < inside.row_first
                || range.col_first < inside.col_first
                || range.row_last > inside.row_last
                || range.col_last > inside.col_last
        }),
        // A merge belongs to its first cell. The cells it covers are not
        // an address of it.
        MergeMode::Enable | MergeMode::Disable => {
            let anchors: HashSet<Rect> = areas.iter().map(|(_, cell)| *cell).collect();
            ranges.retain(|range| {
                single_cell((range.row_first, range.col_first))
                    .map_or(true, |anchor| !anchors.contains(&anchor))
            });
        },
    }
    if ranges.len() != before {
        edit.set_merged_ranges(sheet, ranges).map_err(merge_error)?;
    }
    Ok(())
}

/// Refuse a value that does not fit the selected elements.
fn check(targets: &Targets, mode: &MergeMode) -> Result<()> {
    let single = |range: &Rect| range.rows() == 1 && range.columns() == 1;
    match (mode, targets.family) {
        (MergeMode::Enable | MergeMode::Sweep, Family::Cell)
        | (MergeMode::Enable | MergeMode::Disable | MergeMode::Sweep, Family::Sheet) => {
            Err(unsupported_target())
        },
        (MergeMode::Enable, Family::Range) if targets.areas.iter().any(|(_, r)| single(r)) => {
            Err(invalid(FileFormat::Xlsb, SINGLE_CELL))
        },
        (MergeMode::Explicit(list), family) => {
            if family == Family::Range && targets.areas.iter().any(|(_, r)| list[..] != [*r]) {
                Err(invalid(FileFormat::Xlsb, RANGE_MISMATCH))
            } else if list.iter().any(single) {
                Err(invalid(FileFormat::Xlsb, SINGLE_CELL))
            } else {
                Ok(())
            }
        },
        _ => Ok(()),
    }
}

/// Refuse content for a cell that the same assignment hides under a merge.
fn check_covered(targets: &Targets, mode: &MergeMode) -> Result<()> {
    let covered = match (mode, targets.family) {
        (MergeMode::Enable | MergeMode::Explicit(_), Family::Range) => true,
        (MergeMode::Explicit(list), Family::Cell) => {
            let cells: HashSet<Rect> = targets.areas.iter().map(|(_, cell)| *cell).collect();
            // Look at the cells or at the covered addresses, whichever are fewer.
            list.iter().any(|range| {
                let start = range.start();
                let (row, column) = (start.row().get(), start.column().get());
                if u64::from(range.rows()) * u64::from(range.columns()) > cells.len() as u64 {
                    return cells
                        .iter()
                        .any(|cell| cell.start() != start && range.contains(cell.start()));
                }
                let (end_row, end_column) = range.end();
                (row..end_row).any(|r| {
                    (column..end_column).any(|c| {
                        (r, c) != (row, column)
                            && single_cell((r, c)).is_ok_and(|cell| cells.contains(&cell))
                    })
                })
            })
        },
        _ => false,
    };
    if covered {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "a merged range shows only its top-left cell, so its other cells take no content",
        )
        .with_format(FileFormat::Xlsb)
        .with_suggestion("write the content to the top-left cell of the merge"));
    }
    Ok(())
}

fn native_range(range: Rect) -> MergedCell {
    let (end_row, end_column) = range.end();
    MergedCell::new(
        range.start().row().get(),
        end_row.saturating_sub(1),
        range.start().column().get(),
        end_column.saturating_sub(1),
    )
}

fn rect(range: &MergedCell) -> Option<Rect> {
    let (end_row, end_column) = (range.row_last + 1, range.col_last + 1);
    Rect::at(range.row_first, range.col_first, end_row, end_column).ok()
}

fn resolve(file: &Xlsb, target: &TargetArg<'_>, limits: &SemanticLimits) -> Result<Targets> {
    let mut family = None;
    let mut areas = Vec::new();
    let mut push = |node: Node<'_>| -> Result<()> {
        let (found, area) = match node.item() {
            Item::Range(range) => (Family::Range, range.rect),
            Item::Cell(cell) => (Family::Cell, single_cell(cell.at)?),
            Item::Sheet(_) => (Family::Sheet, Rect::ALL),
            _ => return Err(unsupported_target()),
        };
        if *family.get_or_insert(found) != found {
            return Err(Error::new(
                Code::UnsupportedElement,
                "an XLSB merge selector cannot mix ranges, cells, and sheets",
            )
            .with_format(FileFormat::Xlsb)
            .with_property_wire("merge"));
        }
        if areas.len() >= limits.max_expanded_targets() {
            return Err(crate::transaction::Error::Limit {
                kind: crate::transaction::LimitKind::ExpandedTargets,
                observed: areas.len().saturating_add(1),
                maximum: limits.max_expanded_targets(),
            }
            .into());
        }
        areas
            .try_reserve(1)
            .map_err(|_| Error::new(Code::InternalError, "could not reserve XLSB merge targets"))?;
        areas.push((node.sheet_position(), area));
        Ok(())
    };
    if let Some(path) = target.path() {
        push(crate::path::resolve::get(&Nav::new(file), path)?)?;
    } else if let Some(query) = target.query() {
        let walk = crate::query::run(Nav::new(file), query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(Error::new(
                Code::InvalidSelector,
                "the mutation selector contains an unsupported predicate",
            )
            .with_format(FileFormat::Xlsb));
        }
        for node in walk.write_targets(Code::UnsupportedElement) {
            push(node?)?;
        }
    } else {
        return Err(
            Error::new(Code::InvalidArgument, "the mutation target is empty")
                .with_format(FileFormat::Xlsb),
        );
    }
    file.check_source_for_replay()?;
    let family = family.ok_or_else(|| {
        Error::new(
            Code::ZeroMatches,
            "the mutation selector matched no element",
        )
        .with_format(FileFormat::Xlsb)
    })?;
    Ok(Targets { family, areas })
}

fn single_cell((row, column): (u32, u32)) -> Result<Rect> {
    Rect::at(row, column, row + 1, column + 1).map_err(|_| {
        Error::new(Code::InvalidPath, "the XLSB cell reference is invalid")
            .with_format(FileFormat::Xlsb)
    })
}

fn unsupported_target() -> Error {
    Error::new(
        Code::UnsupportedElement,
        "the XLSB merge property requires a worksheet range, cell, or sheet",
    )
    .with_format(FileFormat::Xlsb)
    .with_property_wire("merge")
}

/// Preserve typed refusal classification while attaching merge guidance.
fn merge_error(error: litchi_xlsb::package::PackageError) -> Error {
    match error {
        error @ litchi_xlsb::package::PackageError::Refused(_) => native_error(error)
            .with_property_wire("merge")
            .with_suggestion("name an existing merge exactly, or a range clear of other merges"),
        error @ litchi_xlsb::package::PackageError::MergeOverlapsTable { .. } => {
            native_error(error).with_property_wire("merge")
        },
        litchi_xlsb::package::PackageError::UnsupportedFeature(_)
        | litchi_xlsb::package::PackageError::MergedCell(_)
        | litchi_xlsb::package::PackageError::InvalidFormat(_) => Error::new(
            Code::InvalidArgument,
            "the XLSB range overlaps a different merge or is not a valid merge",
        )
        .with_format(FileFormat::Xlsb)
        .with_property_wire("merge")
        .with_suggestion("name an existing merge exactly, or a range clear of other merges"),
        error => native_error(error),
    }
}
