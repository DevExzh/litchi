//! Change and remove the PivotTables of a worksheet with their saved results.

mod remove;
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

/// One report of a worksheet as it is stored.
struct Existing {
    /// The name of its worksheet.
    sheet: String,
    uri: PackURI,
    name: String,
    table: Rect,
    /// The name and the selection of each report filter above the table.
    pages: Vec<Rect>,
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
        let pages = filters(&definition, area.start(), table.filter_fields.len() as u32);
        Ok(Self {
            sheet: book
                .sheet(sheet)?
                .map(|sheet| sheet.name().to_owned())
                .unwrap_or_default(),
            name: table.name,
            uri,
            table: area,
            pages,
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
fn filters(definition: &Element, table: Address, fields: u32) -> Vec<Rect> {
    let location = definition.child("location");
    let count = |key: &str| location.and_then(|l| l.number(key));
    let columns = count("colPageCount").unwrap_or(1).clamp(1, fields.max(1));
    let rows = count("rowPageCount")
        .unwrap_or(fields.div_ceil(columns))
        .min(fields);
    let Some(top) = table.row().get().checked_sub(rows + 1) else {
        return Vec::new();
    };
    let across = definition.flag("pageOverThenDown", false);
    (0..fields.min(rows.saturating_mul(columns)))
        .filter_map(|index| {
            let (row, pair) = if across {
                (index / columns, index % columns)
            } else {
                (index % rows, index / rows)
            };
            let (row, left) = (top + row, table.column().get() + pair * 3);
            Rect::new(Address::at(row, left).ok()?, row + 1, left + 2).ok()
        })
        .collect()
}

#[cold]
#[inline(never)]
fn refused(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedContent, "edit_pivot", reason)
}
