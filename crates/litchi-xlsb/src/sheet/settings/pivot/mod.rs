//! Worksheet PivotTables, their saved cells and workbook cache bindings.
mod change;
mod parts;
mod remove;
mod settings;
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
use litchi_opc::PackURI;
use litchi_sheet::{
    Cell, Rect,
    pivot::{self, Create, Display, Grid},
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
#[cold]
#[inline(never)]
fn unsupported(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedProperty, "source", reason)
}

/// The writer has no records for the options that follow a standard report.
fn encodable(request: &Create, adding: bool) -> Result<()> {
    let (s, by) = (&request.settings, &request.selection);
    for (key, set) in [
        ("blankRows", adding && s.blank_rows.is_some()),
        (
            "repeatLabels",
            (adding && s.repeat_labels.is_some()) || s.repeat_inner,
        ),
        ("mergeLabels", s.merge_labels.is_some()),
        ("sort", by.order.is_some()),
        ("topN", by.top_n.is_some() || by.clear_top),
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

/// The versions that create, refresh and may refresh a new cache.
const NEW: [u8; 3] = [3, 8, 3];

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
        encodable(request, true)?;
        let mut stage = Staged::of_package(self)?;
        let uri = stage.worksheet(sheet)?;
        let book = stage.workbook()?;
        let (target, ordinal) = target(&book, sheet)?;
        let mut source = source::read(&book, sheet, request)?;
        source.set_refresh(false, NEW);
        let anchor = request.anchor(sheet, &source)?;
        let mut names = std::collections::HashSet::new();
        for view in book.pivot_views() {
            names.insert(excel_key(view.name()));
        }
        let name = pivot::name(&names, request.settings.name.as_deref(), excel_key)?;
        let grid = Grid::new(&source, request, anchor)?;
        ensure_apart(
            &grid.areas,
            (source.sheet == sheet).then_some(source.area),
            &book,
            ordinal,
            sheet,
            target.worksheet(),
            None,
        )?;
        let readers = cells(
            &mut stage,
            &uri,
            &book,
            ordinal,
            &grid.areas,
            &[],
            grid.cells,
        )?;
        let (id, cache) = parts::cache(&mut stage, &source)?;
        let table = view::encode(
            &name,
            id,
            &grid.view,
            &view::Frame::new(request),
            request,
            grid.areas[0],
            stage.raw_limits(),
        )?;
        let index = parts::table(&mut stage, &uri, &cache, table)?;
        let commit = if readers.is_empty() {
            Commit::new(stage.commit_with_snapshot_limit(options.max_snapshot_bytes_value())?)
        } else {
            remove::recalculate(stage, &book, options, readers)?
        };
        Ok((commit, index))
    }
}

#[inline(never)]
fn target(book: &Workbook, sheet: usize) -> Result<(crate::sheet::Grid, usize)> {
    let target = book
        .grid(sheet)?
        .ok_or(Error::WorksheetNotFound(Some(sheet)))?;
    let ws = target.worksheet();
    if ws.sheet_protection().is_some_and(|p| p.locked) {
        return Err(unsupported(
            "a pivot on a protected worksheet cannot be written",
        ));
    }
    let ordinal = book
        .worksheet_for_catalog_position(sheet)
        .ok_or(Error::WorksheetNotFound(Some(sheet)))?;
    Ok((target, ordinal))
}

/// Check all reserved areas before the first cell is changed.
#[inline(never)]
fn ensure_apart(
    areas: &[Rect],
    source: Option<Rect>,
    book: &Workbook,
    ordinal: usize,
    sheet: usize,
    ws: &crate::Worksheet,
    ignore: Option<(&pivot::PivotTable, &[Rect])>,
) -> Result<()> {
    let shared = |[top, bottom, left, right]: [u32; 4]| -> Result<()> {
        for area in areas {
            let [a, b, c, d] = bounds(*area);
            if top <= b && a <= bottom && left <= d && c <= right {
                return Err(pivot::Error::Occupied(Cell::at(a.max(top), c.max(left))?).into());
            }
        }
        Ok(())
    };
    if let Some(source) = source {
        shared(bounds(source))?;
    }
    for m in ws.merged_cells() {
        if let Some((_, old)) = ignore {
            if within(old, m) {
                continue;
            }
            if old.iter().any(|area| {
                let [a, b, c, d] = bounds(*area);
                a <= m.row_last && m.row_first <= b && c <= m.col_last && m.col_first <= d
            }) {
                return Err(unsupported(
                    "a merged range extends outside this pivot table",
                ));
            }
        }
        shared([m.row_first, m.row_last, m.col_first, m.col_last])?;
    }
    for t in book.tables_on_sheet(ordinal) {
        let r = t.range;
        shared([r.first_row, r.last_row, r.first_column, r.last_column])?;
    }
    for view in book.pivot_views() {
        if view.sheet_index() != sheet
            || ignore.is_some_and(|(t, _)| t.cache_id == view.cache_id() && t.name == view.name())
        {
            continue;
        }
        let rect = view
            .location()
            .ok_or_else(|| unsupported("unknown pivot location"))?;
        let [mut top, bottom, left, mut right] = bounds(rect);
        let (rows, cols) = view.pages;
        if rows != 0 || cols != 0 {
            top = top.saturating_sub(rows.saturating_add(1));
            right = right.max(left.saturating_add(cols.saturating_mul(3).saturating_sub(2)));
        }
        shared([top, bottom, left, right])?;
    }
    Ok(())
}

#[inline(never)]
fn within(areas: &[Rect], m: &crate::merged_cells::MergedCell) -> bool {
    areas.iter().any(|area| {
        let [a, b, c, d] = bounds(*area);
        a <= m.row_first && m.row_last <= b && c <= m.col_first && m.col_last <= d
    })
}

/// Clear the cells of the `old` areas and write those of the new ones.
fn cells(
    stage: &mut Staged,
    uri: &PackURI,
    book: &Workbook,
    ordinal: usize,
    areas: &[Rect],
    old: &[Rect],
    output: Vec<pivot::OutputCell>,
) -> Result<Vec<super::OutdatedResult>> {
    let before = book.cell_values(ordinal)?;
    let mut clear = Vec::new();
    let mut strings = false;
    for cell in before.cells() {
        let r = cell.reference();
        let at = Cell::at(r.row(), r.column())?;
        if old.iter().any(|a| a.contains(at)) {
            strings |= matches!(cell.value(), Value::SharedStringIndex(_));
            clear.push(r);
        } else if areas.iter().any(|a| a.contains(at)) && !matches!(cell.value(), Value::Blank) {
            return Err(pivot::Error::Occupied(at).into());
        }
    }
    let mut draft = before.into_draft();
    for r in clear {
        draft.scalar_assignment_guard(r)?;
        draft.remove(r)?;
    }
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
    let mut data = patch.after().to_vec();
    if !old.is_empty()
        && book
            .grid(book.catalog_position_for_worksheet(ordinal)?)?
            .is_some_and(|g| g.worksheet().merged_cells().iter().any(|m| within(old, m)))
    {
        let limits = book.raw_limits_value();
        let mut block = Workbook::inspect_merge_block(&data, limits)?;
        block.ranges.retain(|m| !within(old, m));
        let (start, end) = block.edit_span(&data, limits)?;
        let replacement = Workbook::serialize_merge_block(&block.ranges, limits)?;
        data = crate::part_edit::splice(&data, start..end, &replacement);
    }
    stage.replace_worksheet(uri, data)?;
    if strings {
        stage.recount_strings(book)?;
    }
    // Only changed output values can invalidate readers. Clearing and
    // restoring the same value in the draft is not an input change.
    book.cell_readers(ordinal, patch.changes())
}
