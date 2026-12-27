//! Worksheet PivotTables, their saved cells and workbook cache bindings.
mod parts;
mod source;
mod view;

use super::{Commit, EditOptions, Result, Staged};
use crate::{
    Package, Workbook,
    cell_values::{Reference, StyleIndex, Value},
    package::error::Error,
};
use litchi_core::edit::RefusalKind;
use litchi_ooxml_common::excel_key;
use litchi_sheet::{
    Cell, Rect,
    pivot::{self, Create, Display, Grid, Source},
};

impl From<pivot::Error> for Error {
    #[cold]
    #[inline(never)]
    fn from(e: pivot::Error) -> Self {
        match e {
            pivot::Error::Refused(r) => Self::Refused(r),
            e @ (pivot::Error::Occupied(_)
            | pivot::Error::PivotField { .. }
            | pivot::Error::Coordinate(_)
            | pivot::Error::Range(_)) => Self::Pivot(e),
        }
    }
}
fn unsupported(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedProperty, "source", reason)
}

/// The writer has no records for the options that follow a standard report.
fn encodable(request: &Create) -> Result<()> {
    let (s, by) = (&request.settings, &request.selection);
    for (key, set) in [
        ("blankRows", s.blank_rows.is_some()),
        ("repeatLabels", s.repeat_labels.is_some()),
        ("mergeLabels", s.merge_labels.is_some()),
        ("sort", by.order.is_some()),
        ("topN", by.top_n.is_some()),
        ("labelFilter", by.label_filter.is_some()),
        (
            "showDataAs",
            request.displays.iter().any(|d| *d != Display::Normal),
        ),
    ] {
        if set {
            return Err(Error::refused(
                RefusalKind::UnsupportedProperty,
                key,
                "this pivot option cannot be written to an XLSB workbook",
            ));
        }
    }
    Ok(())
}

fn bounds(area: Rect) -> [u32; 4] {
    [
        area.start().row().get(),
        area.end().0 - 1,
        area.start().column().get(),
        area.end().1 - 1,
    ]
}

impl Package {
    /// Add a worksheet PivotTable and return its commit and zero-based sheet-local index.
    ///
    /// # Errors
    ///
    /// Refuses unsuitable sources, unsupported layouts and occupied destinations.
    pub fn add_pivot(
        &self,
        sheet: usize,
        request: &Create,
        options: EditOptions,
    ) -> Result<(Commit, usize)> {
        request.validate()?;
        encodable(request)?;
        let mut stage = Staged::of_package(self)?;
        let uri = stage.worksheet(sheet)?;
        let book = stage.workbook()?;
        let target = book
            .grid(sheet)?
            .ok_or(Error::WorksheetNotFound(Some(sheet)))?;
        let ws = target.worksheet();
        if ws.sheet_protection().is_some_and(|p| p.locked) {
            return Err(unsupported(
                "a pivot on a protected worksheet cannot be written",
            ));
        }
        let source = source::read(&book, sheet, request)?;
        let anchor = request.anchor(sheet, &source)?;
        let mut names = std::collections::HashSet::new();
        for view in book.pivot_views() {
            names.insert(excel_key(view.name()));
        }
        let name = pivot::name(&names, request.settings.name.as_deref(), excel_key)?;
        let grid = Grid::new(&source, request, anchor)?;
        let ordinal = book
            .worksheet_for_catalog_position(sheet)
            .ok_or(Error::WorksheetNotFound(Some(sheet)))?;
        ensure_empty(&grid, &source, &book, ordinal, sheet, ws)?;
        let data = cells(&book, ordinal, &grid.areas, grid.cells)?;
        stage.replace_worksheet(&uri, data)?;
        let (id, cache) = parts::cache(&mut stage, &source)?;
        let table = view::encode(
            &name,
            id,
            &grid.view,
            request,
            grid.areas[0],
            stage.raw_limits(),
        )?;
        let index = parts::table(&mut stage, &uri, &cache, table)?;
        Ok((
            Commit::new(stage.commit_with_snapshot_limit(options.max_snapshot_bytes_value())?),
            index,
        ))
    }
}

fn ensure_empty(
    grid: &Grid,
    source: &Source,
    book: &Workbook,
    ordinal: usize,
    sheet: usize,
    ws: &crate::Worksheet,
) -> Result<()> {
    let shared = |[top, bottom, left, right]: [u32; 4]| -> Result<()> {
        for area in &grid.areas {
            let [a, b, c, d] = bounds(*area);
            if top <= b && a <= bottom && left <= d && c <= right {
                return Err(pivot::Error::Occupied(Cell::at(a.max(top), c.max(left))?).into());
            }
        }
        Ok(())
    };
    if source.sheet == sheet {
        shared(bounds(source.area))?;
    }
    for m in ws.merged_cells() {
        shared([m.row_first, m.row_last, m.col_first, m.col_last])?;
    }
    for t in book.tables_on_sheet(ordinal) {
        let r = t.range;
        shared([r.first_row, r.last_row, r.first_column, r.last_column])?;
    }
    for report in book.iter_pivot_reports(sheet, Default::default())? {
        shared(bounds(report?.occupied_area()?))?;
    }
    Ok(())
}

fn cells(
    book: &Workbook,
    ordinal: usize,
    areas: &[Rect],
    output: Vec<pivot::OutputCell>,
) -> Result<Vec<u8>> {
    let before = book.cell_values(ordinal)?;
    for cell in before.cells() {
        let r = cell.reference();
        let at = Cell::at(r.row(), r.column())?;
        if areas.iter().any(|a| a.contains(at)) && !matches!(cell.value(), Value::Blank) {
            return Err(pivot::Error::Occupied(at).into());
        }
    }
    let mut draft = before.into_draft();
    for (at, value, style) in output {
        let r = Reference::new(at.row().get(), at.column().get())?;
        draft.scalar_assignment_guard(r)?;
        let mut format = 0;
        if let Some(cell) = draft.current_cell(r)? {
            format = cell.style().get();
            draft.remove(r)?;
        }
        let value = match value {
            pivot::Value::Number(n) => Value::Number(n),
            pivot::Value::Text(text) => Value::InlineString(text),
            pivot::Value::Error(e) => Value::Error(crate::package::pivot::write::error_code(&e)?),
            pivot::Value::Date(_) => {
                return Err(unsupported("a pivot date needs a numeric worksheet date"));
            },
        };
        draft.insert(r, StyleIndex::new(style.unwrap_or(format))?, value)?;
    }
    let (_, patch) = draft.finish()?;
    Ok(patch.after().to_vec())
}
