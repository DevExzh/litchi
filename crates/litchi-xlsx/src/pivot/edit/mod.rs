//! Change and remove the PivotTables of a worksheet with their saved results.

mod read;
pub(super) use read::replayable;
mod rebuild;
mod remove;
pub(super) use remove::recalculate;
mod slicer;
pub(crate) use slicer::positions;
mod tree;
mod uses;

use crate::error::{Result, invalid};
use crate::part_edit::{Staged, exclusively_owned};
use crate::workbook::worksheet::related_names;
use crate::{Address, Error, Rect};
use litchi_core::edit::RefusalKind;
use litchi_opc::PackURI;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use tree::Element;
pub(super) use tree::mark;

/// One report of a worksheet as it is stored.
struct Existing {
    /// The name of its worksheet.
    sheet: String,
    uri: PackURI,
    name: String,
    table: Rect,
    /// The name and the selection of each report filter above the table.
    pages: Vec<Rect>,
    definition: Element,
}

impl Existing {
    fn read(stage: &Staged, book: &crate::Workbook, sheet: usize, index: usize) -> Result<Self> {
        let package = stage.opc();
        let owner = stage.worksheet(sheet)?;
        let uri = related_names(
            package.get_part(&owner)?.rels(),
            &[rt::PIVOT_TABLE, rt::STRICT_PIVOT_TABLE],
        )?
        .into_iter()
        .nth(index)
        .ok_or_else(|| invalid("missing pivot table"))?;
        let part = package.get_part(&uri)?;
        if part.content_type() != ct::SML_PIVOT_TABLE || !exclusively_owned(package, [&uri])? {
            return Err(refused("the pivot table belongs to several worksheets"));
        }
        crate::source_limits::validate_xml_limits(part.blob(), package.read_limits())?;
        let table = crate::workbook::worksheet::parse_pivot(part.blob())?;
        let definition = Element::parse(part.blob())?;
        let area = Rect::from_a1(&table.location_ref)?;
        let pages = filters(&definition, area.start(), table.filter_fields.len() as u32)?;
        Ok(Self {
            sheet: book
                .sheet(sheet)?
                .map(|sheet| sheet.name().to_owned())
                .unwrap_or_default(),
            name: table.name,
            uri,
            table: area,
            pages,
            definition,
        })
    }

    /// The cells the report covers.
    fn areas(&self) -> impl Iterator<Item = Rect> {
        self.pages.iter().copied().chain([self.table])
    }
}

/// The cells of the report filters above a table that starts at `table`.
///
/// One free row separates the filters from the table, and one free column
/// separates the pairs of name and selection. The user may fill these and the
/// places that a last, shorter row or column of filters leaves.
fn filters(definition: &Element, table: Address, fields: u32) -> Result<Vec<Rect>> {
    if fields == 0 {
        return Ok(Vec::new());
    }
    let across = definition.flag("pageOverThenDown", false);
    let (rows, columns) = arrangement(definition, fields, across).ok_or_else(|| {
        refused(
            "rowPageCount, colPageCount or pageWrap do not fit the number of filters of this pivot table, so their cells are unknown; save the file in Excel first",
        )
    })?;
    // Filters without room above the table have no cells.
    let Some(top) = table.row().get().checked_sub(rows + 1) else {
        return Ok(Vec::new());
    };
    Ok((0..fields)
        .filter_map(|index| {
            let (row, pair) = if across {
                (index / columns, index % columns)
            } else {
                (index % rows, index / rows)
            };
            let (row, left) = (top + row, table.column().get() + pair * 3);
            Rect::new(Address::at(row, left).ok()?, row + 1, left + 2).ok()
        })
        .collect())
}

/// The rows and columns of the filters, if the file leaves only one choice.
fn arrangement(definition: &Element, fields: u32, across: bool) -> Option<(u32, u32)> {
    let location = definition.child("location");
    // A count that cannot be read fits no arrangement.
    let count = |key: &str| {
        let text = location?.attr(key)?;
        Some(text.trim().parse::<u32>().unwrap_or(0))
    };
    let (rows, columns) = (count("rowPageCount"), count("colPageCount"));
    let wrap = definition.number("pageWrap").unwrap_or(0);
    if rows.is_none() && columns.is_none() {
        let column = fields == 1 || !across && (wrap == 0 || wrap >= fields);
        return column.then_some((fields, 1));
    }
    // Each row or column but the last is full.
    let fits = |full: &u32| {
        let other = fields.div_ceil(*full);
        let (r, c) = if across {
            (other, *full)
        } else {
            (*full, other)
        };
        rows.is_none_or(|rows| rows == r) && columns.is_none_or(|columns| columns == c)
    };
    let mut choices = (1..=fields).filter(fits);
    let first = choices.next()?;
    let full = match choices.next() {
        None => first,
        // One count allows several arrangements, and the setting decides.
        Some(_) => Some(wrap).filter(|wrap| (1..=fields).contains(wrap) && fits(wrap))?,
    };
    let other = fields.div_ceil(full);
    Some(if across { (other, full) } else { (full, other) })
}

#[cold]
#[inline(never)]
fn refused(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedContent, "edit_pivot", reason)
}
