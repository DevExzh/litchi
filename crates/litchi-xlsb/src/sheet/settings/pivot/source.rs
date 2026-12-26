//! Bind a worksheet source and feed its saved values into the report calculator.
use super::Result;
use crate::Workbook;
use litchi_core::sheet::{Cell as _, CellValue, WorkbookTrait as _};
use litchi_ooxml_common::excel_key;
use litchi_sheet::{
    Rect,
    number_format::builtin,
    pivot::{Create, Input, Reference, Source, cache::Item},
};

#[inline(never)]
pub(super) fn read(book: &Workbook, target: usize, request: &Create) -> Result<Source> {
    let lookup = |name: &str| book.sheet(name).ok().flatten().map(|s| s.position().get());
    let source = Reference::parse(&request.source, target, &lookup)?;
    let key = excel_key(source.name());
    let (sheet, area, named, qualified) = if let Some(area) = source.area {
        (source.sheet, area, None, true)
    } else if let Some((ordinal, t)) = book.structured_tables().iter().find(|(_, t)| {
        [&t.display_name, &t.name]
            .into_iter()
            .flatten()
            .any(|n| excel_key(n) == key)
    }) {
        let owner = book.catalog_position_for_worksheet(*ordinal)?;
        let r = t.range;
        let range = Rect::at(
            r.first_row,
            r.first_column,
            r.last_row + 1,
            r.last_column + 1,
        )?;
        let area = source.table(owner, range, t.header_row_count, t.totals_row_count)?;
        (
            owner,
            area,
            t.display_name.clone().or_else(|| t.name.clone()),
            false,
        )
    } else {
        let d = book
            .defined_name_entries()?
            .into_iter()
            .filter(|d| d.scope.is_none_or(|s| s == source.sheet) && excel_key(&d.name) == key)
            .max_by_key(|d| d.scope.is_some())
            .ok_or_else(Reference::missing)?;
        let (owner, area) =
            Reference::defined(d.formula.as_deref().unwrap_or_default(), d.scope, &lookup)?;
        (owner, area, Some(d.name), d.scope.is_some())
    };
    let grid = book.grid(sheet)?.ok_or_else(Reference::missing)?;
    let scan = |plain: &[usize]| -> Result<Source> {
        let mut input = Input::new(
            sheet,
            area,
            qualified.then(|| grid.name().to_owned()),
            named.clone(),
            book.is_1904_date_system(),
            excel_key,
        )?;
        let mut cells = grid.cells_in(area)?.peekable();
        for row in area.start().row().get()..area.end().0 {
            for col in area.start().column().get()..area.end().1 {
                let Some(cell) = cells.next_if(|cell| {
                    crate::Cell::row(cell) == row && crate::Cell::column(cell) == col
                }) else {
                    input.item(Item::Missing)?;
                    continue;
                };
                let value = cell.cached_value().unwrap_or_else(|| cell.value());
                let number = match value {
                    // The reader stores exact integral Xnums as i64. A cache
                    // uses the original binary64 representation for both.
                    #[expect(
                        clippy::cast_precision_loss,
                        reason = "this integer was decoded from a worksheet Xnum"
                    )]
                    CellValue::Int(i) => *i as f64,
                    CellValue::Float(n) | CellValue::DateTime(n) => *n,
                    CellValue::Formula { .. } => {
                        input.unavailable()?;
                        continue;
                    },
                    CellValue::Bool(b) => {
                        input.item(Item::Boolean(*b))?;
                        continue;
                    },
                    CellValue::String(s) if !s.is_empty() => {
                        input.item(Item::String(s.clone()))?;
                        continue;
                    },
                    CellValue::Error(e) => {
                        input.item(Item::Error(e.clone()))?;
                        continue;
                    },
                    CellValue::Empty | CellValue::String(_) => {
                        input.item(Item::Missing)?;
                        continue;
                    },
                };
                let id = book.style_for_cell(cell).map_or(0, |xf| xf.num_fmt_id);
                let code = book
                    .styles()
                    .get_num_fmt(id)
                    .or_else(|| builtin(id))
                    .unwrap_or("General");
                input.number(
                    number,
                    cell.style_id(),
                    id,
                    code,
                    book.styles().is_date_format(id),
                    plain,
                )?;
            }
        }
        Ok(input.finish()?)
    };
    let source = scan(&[])?;
    let plain = source.plain(&request.values);
    if plain.is_empty() {
        Ok(source)
    } else {
        scan(&plain)
    }
}
