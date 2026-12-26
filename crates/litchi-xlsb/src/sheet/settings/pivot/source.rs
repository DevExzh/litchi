//! Bind a worksheet source and feed its saved values into the report calculator.
use super::{Error, Result, unsupported};
use crate::Workbook;
use litchi_core::{
    edit::RefusalKind,
    sheet::{Cell as _, CellValue, WorkbookTrait as _},
};
use litchi_ooxml_common::excel_key;
use litchi_sheet::{
    Rect,
    names::split_pivot_source_name,
    number_format::builtin,
    pivot::{Create, Input, Source, cache::Item},
};

pub(super) fn read(book: &Workbook, target: usize, request: &Create) -> Result<Source> {
    let text = request.source.trim();
    let missing = || {
        Error::refused(
            RefusalKind::InvalidValue,
            "source",
            "expected a local range, table or defined name",
        )
    };
    let (text, whole) = match text.split_at_checked(text.len().saturating_sub(6)) {
        Some((table, area)) if area.eq_ignore_ascii_case("[#all]") => (table, true),
        _ => (text, false),
    };
    if text.contains(['[', ']']) {
        return Err(missing());
    }
    let (qualifier, name) = split_pivot_source_name(text);
    let name = name.trim();
    let sheet = match qualifier.as_deref() {
        Some(s) => book
            .sheet(s)?
            .or(book.sheet(s.trim())?)
            .ok_or_else(missing)?
            .position()
            .get(),
        None => target,
    };
    let key = excel_key(name);
    let (sheet, area, named, qualified) = if !whole && let Ok(area) = Rect::from_a1(name) {
        (sheet, area, None, true)
    } else if let Some((ordinal, t)) = book.structured_tables().iter().find(|(_, t)| {
        [&t.display_name, &t.name]
            .into_iter()
            .flatten()
            .any(|n| excel_key(n) == key)
    }) {
        let owner = book.catalog_position_for_worksheet(*ordinal)?;
        if (qualifier.is_some() && owner != sheet) || t.header_row_count == 0 {
            return Err(missing());
        }
        let r = t.range;
        let area = Rect::at(
            r.first_row,
            r.first_column,
            (r.last_row + 1).saturating_sub(t.totals_row_count),
            r.last_column + 1,
        )
        .map_err(|_range| missing())?;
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
            .filter(|d| d.scope.is_none_or(|s| s == sheet) && excel_key(&d.name) == key)
            .max_by_key(|d| d.scope.is_some())
            .ok_or_else(missing)?;
        let text = d.formula.as_deref().unwrap_or_default();
        let (owner, range) = split_pivot_source_name(text);
        let owner = owner
            .filter(|_| !text.contains(['[', ']']))
            .ok_or_else(|| unsupported("a named pivot source needs a local worksheet range"))?;
        let single = || unsupported("a named pivot source needs a single range");
        let owner = book
            .sheet(owner.as_str())?
            .ok_or_else(single)?
            .position()
            .get();
        if d.scope.is_some() && owner != sheet {
            return Err(unsupported("a local name must refer to its own sheet"));
        }
        (
            owner,
            Rect::from_a1(&range).map_err(|_range| single())?,
            Some(d.name),
            d.scope.is_some(),
        )
    };
    let grid = book.grid(sheet)?.ok_or_else(missing)?;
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
