//! Add a worksheet PivotTable and its saved result in the same package edit.

pub(super) use litchi_sheet::pivot::keep;
pub(super) mod grid;
pub(super) mod occupied;
pub(super) mod parts;
pub(super) mod source;
pub(super) mod view;

use crate::part_edit::Staged;
use crate::sheet::settings::Commit;
use crate::{EditOptions, Error, Package, Result};
use litchi_core::edit::RefusalKind;
use litchi_sheet::pivot::Create;
use source::Source;

#[cold]
#[inline(never)]
pub(super) fn bad(key: &'static str, reason: &'static str) -> Error {
    Error::refused(RefusalKind::InvalidValue, key, reason)
}

#[cold]
#[inline(never)]
pub(super) fn unsupported(key: &'static str, reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedProperty, key, reason)
}

impl Package {
    /// Read the worksheet cache that would be used by a pivot add.
    ///
    /// # Errors
    ///
    /// Returns an error when the destination or source cannot be resolved.
    #[doc(hidden)]
    pub fn pivot_source(&self, sheet: usize, request: &Create) -> Result<Source> {
        let book = self.workbook_ref();
        let target = book
            .sheet(sheet)?
            .ok_or_else(|| bad("position", "missing destination sheet"))?;
        source::read(book, &target, request.source.trim(), &request.values)
    }

    /// Create a pivot on a zero-based worksheet and return its commit and
    /// zero-based index in the worksheet's pivot collection.
    ///
    /// # Errors
    ///
    /// Refuses invalid headings, missing fields, unsafe sources and occupied
    /// destinations. No part is published on failure.
    pub fn add_pivot(
        &self,
        sheet: usize,
        request: &Create,
        options: EditOptions,
    ) -> Result<(Commit, usize)> {
        request.validate()?;
        let mut stage = Staged::new_with_options(self, "add_pivot", options)?;
        let uri = stage.worksheet(sheet)?;
        let book = self.workbook_ref();
        let target = book
            .sheet(sheet)?
            .ok_or_else(|| bad("position", "missing destination sheet"))?;
        occupied::ensure_unlocked(&target)?;
        let source = source::read(book, &target, request.source.trim(), &request.values)?;
        let anchor = request.anchor(sheet, &source)?;
        let name = parts::name(stage.opc(), request.settings.name.as_deref())?;
        let grid = grid::Grid::new(&source, request, anchor)?;
        occupied::ensure_empty(&target, &source, &grid.areas, &[], None, None)?;
        let cells = grid::actions(grid.cells)?;
        let xml = crate::raw::worksheet::edit::rewrite(stage.blob(&uri)?, target.name(), cells)?;
        let xml = add_merges(xml, target.name(), grid.merges)?;
        let (id, cache) = parts::cache(&mut stage, book, source)?;
        let table = view::xml(&grid.view, &name, id, request)?;
        stage.replace_blob(&uri, xml)?;
        let index = parts::table(&mut stage, &uri, &cache, table)?;
        if crate::workbook::edit::arrays::invalidate_region(book, &mut stage, sheet, &grid.areas)? {
            super::edit::recalculate(&mut stage, book)?;
        }
        Ok((Commit::new(stage.commit()?), index))
    }
}

pub(super) fn add_merges(xml: Vec<u8>, sheet: &str, add: Vec<crate::Rect>) -> Result<Vec<u8>> {
    use crate::raw::worksheet::edit::{MergePlan, rewrite_merges};
    if add.is_empty() {
        return Ok(xml);
    }
    rewrite_merges(
        &xml,
        sheet,
        MergePlan {
            add,
            ..Default::default()
        },
    )
}

impl From<litchi_sheet::pivot::Error> for Error {
    #[cold]
    #[inline(never)]
    fn from(value: litchi_sheet::pivot::Error) -> Self {
        use litchi_sheet::pivot::Error as E;
        match value {
            E::Occupied(at) => Self::PivotOccupied(at),
            E::Refused(e) => Self::Refused(e),
            E::PivotField { key, name, reason } => Self::PivotField { key, name, reason },
            E::Coordinate(e) => Self::Coordinate(e),
            E::Range(e) => Self::Range(e),
        }
    }
}
