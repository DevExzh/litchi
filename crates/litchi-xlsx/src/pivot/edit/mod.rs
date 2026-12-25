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
    /// The report filters above the table.
    pages: Option<Rect>,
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
        let location = definition.child("location");
        let count = |key: &str| location.and_then(|l| l.number(key));
        let fields = table.filter_fields.len() as u32;
        let rows = count("rowPageCount").unwrap_or(fields).min(fields);
        let columns = count("colPageCount").unwrap_or(1).clamp(1, fields.max(1));
        // One free row separates the filters from the table, and one free
        // column separates the pairs of name and selection.
        let top = area.start().row().get().checked_sub(rows + 1);
        let pages = match top {
            Some(top) if rows > 0 => {
                let left = area.start().column().get();
                Rect::new(
                    Address::at(top, left)?,
                    top + rows,
                    (left + columns * 3 - 1).min(litchi_sheet::COLUMNS),
                )
                .ok()
            },
            _ => None,
        };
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
        self.pages.into_iter().chain([self.table])
    }
}

#[cold]
#[inline(never)]
fn refused(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedContent, "edit_pivot", reason)
}
