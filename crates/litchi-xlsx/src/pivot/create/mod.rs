//! Add a worksheet PivotTable and its saved result in the same package edit.

mod calculate;
pub(super) mod display;
pub(super) mod grid;
pub(super) mod keep;
pub(super) mod occupied;
pub(super) mod parts;
pub(super) mod selection;
pub(super) mod source;
mod view;

use crate::part_edit::Staged;
use crate::pivot::{Settings, fields::Subtotal};
use crate::sheet::settings::Commit;
use crate::{Address, EditOptions, Error, Package, Result};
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
    /// Calculations in measure order. An empty list keeps the existing calculations.
    pub displays: Vec<display::Display>,
    pub selection: selection::Selection,
    pub show_drill: Option<bool>,
}

#[cold]
#[inline(never)]
fn bad(key: &'static str, reason: &'static str) -> Error {
    Error::refused(RefusalKind::InvalidValue, key, reason)
}

#[cold]
#[inline(never)]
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
        if request.settings.subtotals.is_some() && request.settings.default_subtotal.is_some() {
            return Err(bad("subtotals", "use subtotals or defaultSubtotal"));
        }
        let mut stage = Staged::new_with_options(self, "add_pivot", options)?;
        let uri = stage.worksheet(sheet)?;
        let book = self.workbook_ref();
        let target = book
            .sheet(sheet)?
            .ok_or_else(|| bad("position", "missing destination sheet"))?;
        occupied::ensure_unlocked(&target)?;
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
        let grid = grid::Grid::build(&source, request, &keep::Keep::default(), anchor)?;
        occupied::ensure_empty(&target, &source, &grid.areas, &[], None, None)?;
        let xml =
            crate::raw::worksheet::edit::rewrite(stage.blob(&uri)?, target.name(), grid.cells)?;
        let xml = add_merges(xml, target.name(), grid.merges)?;
        let (id, cache) = parts::cache(&mut stage, book, source)?;
        let table = grid.view.xml(&name, id, request)?;
        stage.replace_blob(&uri, xml)?;
        let index = parts::table(&mut stage, &uri, &cache, table)?;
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
