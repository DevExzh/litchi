//! Add a worksheet PivotTable and its saved result in the same package edit.

mod calculate;
mod grid;
mod parts;
mod source;
mod view;

use crate::cell::Cell;
use crate::merge::overlaps;
use crate::part_edit::Staged;
use crate::pivot::{Settings, fields::Subtotal};
use crate::sheet::settings::Commit;
use crate::{Address, EditOptions, Error, Package, Rect, Result, Worksheet};
use litchi_core::edit::RefusalKind;
use source::Source;

/// A pivot over a worksheet range, defined name or table. Field names
/// identify source headings. Each value has its own aggregation function.
#[derive(Default, Debug)]
#[non_exhaustive]
pub struct Create {
    pub source: String,
    /// Top left of the output, including any report filters.
    pub position: Option<Address>,
    pub rows: Vec<String>,
    pub cols: Vec<String>,
    pub filters: Vec<String>,
    pub values: Vec<(String, Subtotal)>,
    pub settings: Settings,
    pub show_drill: Option<bool>,
}

#[cold]
fn bad(key: &'static str, reason: &'static str) -> Error {
    Error::refused(RefusalKind::InvalidValue, key, reason)
}

#[cold]
fn unsupported(key: &'static str, reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedProperty, key, reason)
}

impl Package {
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
        for (key, text) in [
            ("style", request.settings.style.name.as_deref()),
            (
                "grandTotalCaption",
                request.settings.grand_total_caption.as_deref(),
            ),
        ] {
            if let Some(text) = text
                && (text.trim().is_empty()
                    || text.encode_utf16().count() > 255
                    || text.chars().any(char::is_control))
            {
                return Err(bad(
                    key,
                    "expected a nonempty pivot caption of at most 255 characters",
                ));
            }
        }
        for (key, option) in [
            ("blankRows", request.settings.blank_rows),
            ("repeatLabels", request.settings.repeat_labels),
        ] {
            if option.is_some() {
                return Err(unsupported(key, "this setting requires an existing report"));
            }
        }
        if request.settings.subtotals.is_some() && request.settings.default_subtotal.is_some() {
            return Err(bad("subtotals", "use subtotals or defaultSubtotal"));
        }
        let mut stage = Staged::new_with_options(self, "add_pivot", options)?;
        let uri = stage.worksheet(sheet)?;
        let book = self.workbook_ref();
        let target = book
            .sheet(sheet)?
            .ok_or_else(|| bad("position", "missing destination sheet"))?;
        if target
            .protection()?
            .sheet_protection()
            .is_some_and(|p| p.sheet_locked())
        {
            return Err(unsupported(
                "source",
                "cannot create a pivot on a protected worksheet",
            ));
        }
        let source = Source::read(book, &target, request.source.trim(), &request.values)?;
        let anchor = match request.position {
            Some(at) => at,
            None if source.sheet.position() == sheet => {
                Address::at(source.area.start().row().get(), source.area.end().1 + 1)
                    .map_err(|_| bad("position", "no room after the source"))?
            },
            None => Address::at(0, 0)?,
        };
        let name = parts::name(stage.opc(), request.settings.name.as_deref())?;
        let grid = grid::Grid::build(&source, request, anchor)?;
        ensure_empty(&target, &source, grid.area)?;
        let xml =
            crate::raw::worksheet::edit::rewrite(stage.blob(&uri)?, target.name(), grid.cells)?;
        let (id, cache) = parts::cache(&mut stage, book, source)?;
        let table = grid.view.xml(&name, id, request)?;
        stage.replace_blob(&uri, xml)?;
        let index = parts::table(&mut stage, &uri, &cache, table)?;
        Ok((Commit::new(stage.commit()?), index))
    }
}

fn ensure_empty(target: &Worksheet, source: &Source, area: Rect) -> Result<()> {
    let occupied = || {
        bad(
            "position",
            "pivot output overlaps its source, content, a table, a merge or another pivot",
        )
    };
    if (target.position() == source.sheet.position() && overlaps(area, source.area))
        || target
            .cells(area)?
            .any(|(_, cell)| !matches!(cell, Cell::Empty))
        || target.merges()?.any(|range| overlaps(area, range))
    {
        return Err(occupied());
    }
    for table in target.tables()? {
        if overlaps(area, table.table().range()?) {
            return Err(occupied());
        }
    }
    for report in target.pivot_reports()? {
        let rect = Rect::from_a1(&report.table.location_ref).map_err(|_| occupied())?;
        let filters = report.table.filter_fields.len() as u32;
        let first =
            rect.start()
                .row()
                .get()
                .saturating_sub(if filters == 0 { 0 } else { filters + 1 });
        let left = rect.start().column().get();
        let width = rect.columns().max(if filters == 0 { 1 } else { 2 });
        if overlaps(
            area,
            Rect::at(first, left, rect.end().0, left + width).map_err(|_| occupied())?,
        ) {
            return Err(occupied());
        }
    }
    Ok(())
}
