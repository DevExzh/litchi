//! Resolve worksheet, table and defined-name sources for SpreadsheetML.
use super::{bad, unsupported};
use crate::cell::{Cell, Value};
use crate::pivot::cache::Item;
use crate::pivot::fields::Subtotal;
use crate::sheet::{equivalent, key};
use crate::{DateSystem, Rect, Result, Workbook, Worksheet};
use litchi_sheet::names::split_pivot_source_name;
pub(in crate::pivot) use litchi_sheet::pivot::Source;

pub(in crate::pivot) fn identity(item: &Item) -> Box<str> {
    litchi_sheet::pivot::identity(item, key)
}
#[inline(never)]
fn resolve(
    book: &Workbook,
    target: &Worksheet,
    text: &str,
) -> Result<(Worksheet, Rect, Option<String>)> {
    let missing = || bad("source", "expected a local range, table or defined name");
    // The whole of a table is what a pivot reads anyway.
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
        Some(s) => match book.sheet(s)? {
            Some(sheet) => sheet,
            None => book.sheet(s.trim())?.ok_or_else(missing)?,
        },
        None => target.clone(),
    };
    if !whole && let Ok(area) = Rect::from_a1(name) {
        return Ok((sheet, area, None));
    }
    if let Some((owner, part)) = book.table(name)? {
        let table = part.table();
        if (qualifier.is_some() && sheet.position() != owner.position())
            || table.header_row_count == Some(0)
        {
            return Err(missing());
        }
        let range = table.range()?;
        let (end, col) = range.end();
        let area = Rect::new(
            range.start(),
            end.saturating_sub(table.totals_row_count.unwrap_or(0)),
            col,
        )
        .map_err(|_| missing())?;
        return Ok((owner, area, Some(table.display_name.clone())));
    }
    let defined = book
        .defined_names()
        .iter()
        .filter(|d| {
            equivalent(&d.name, name)
                && d.local_sheet_id
                    .is_none_or(|id| id as usize == sheet.position())
        })
        .max_by_key(|d| d.local_sheet_id.is_some())
        .ok_or_else(missing)?;
    let reference = defined.reference.trim_start_matches('=');
    let (owner, range) = split_pivot_source_name(reference);
    let Some(owner) = owner.filter(|_| !reference.contains(['[', ']'])) else {
        return Err(unsupported(
            "source",
            "a named pivot source needs a local worksheet range",
        ));
    };
    let owner = book
        .sheet(owner.as_str())?
        .ok_or_else(|| unsupported("source", "a named pivot source needs a single range"))?;
    if defined.local_sheet_id.is_some() && sheet.position() != owner.position() {
        return Err(unsupported(
            "source",
            "a local name must refer to its own sheet",
        ));
    }
    let area = Rect::from_a1(&range)
        .map_err(|_| unsupported("source", "a named pivot source needs a single range"))?;
    Ok((owner, area, Some(defined.name.clone())))
}

/// Read the source for a pivot with the given measures.
///
/// Excel saves dates to the second, which suits labels but not
/// arithmetic. Fractions of a second in a measured column are kept by
/// storing its dates as plain numbers.
pub(in crate::pivot) fn read(
    book: &Workbook,
    target: &Worksheet,
    text: &str,
    values: &[(String, Subtotal)],
) -> Result<Source> {
    let source = scan(book, target, text, &[])?;
    let plain = source.plain(values);
    if plain.is_empty() {
        return Ok(source);
    }
    scan(book, target, text, &plain)
}

#[inline(never)]
fn scan(book: &Workbook, target: &Worksheet, text: &str, plain: &[usize]) -> Result<Source> {
    let (sheet, area, name) = resolve(book, target, text)?;
    // Excel qualifies local names and direct ranges. Global names and
    // tables are identified by name alone.
    let qualified = name.as_ref().is_none_or(|name| {
        book.defined_names()
            .iter()
            .any(|d| d.local_sheet_id == Some(sheet.position() as u32) && equivalent(&d.name, name))
    });

    let mut input = litchi_sheet::pivot::Input::new(
        sheet.position(),
        area,
        qualified.then(|| sheet.name().to_owned()),
        name,
        book.date_system() == DateSystem::Excel1904,
        key,
    )?;
    let mut cells = sheet.cells(area)?.peekable();
    for row in area.start().row().get()..area.end().0 {
        for col in area.start().column().get()..area.end().1 {
            let Some((at, cell)) =
                cells.next_if(|(at, _)| at.row().get() == row && at.column().get() == col)
            else {
                input.item(Item::Missing)?;
                continue;
            };
            let value = match cell {
                Cell::Empty => None,
                Cell::Value(v) => Some(v),
                Cell::Formula(f) if f.cached().is_some() => {
                    f.cached().map(crate::formula::Cache::value)
                },
                _ => {
                    input.unavailable()?;
                    continue;
                },
            };
            let item = match value {
                Some(Value::Text(s)) if !s.as_str().is_empty() => Item::String(s.as_str().into()),
                Some(Value::Bool(b)) => Item::Boolean(*b),
                Some(Value::Error(e)) => Item::Error(e.as_str().into()),
                Some(Value::Date(d)) => {
                    let time = if d.contains('T') { "" } else { "T00:00:00" };
                    Item::DateTime(format!("{}{time}", d.as_str()))
                },
                Some(Value::Number(n)) => {
                    let Some(n) = n.as_f64() else {
                        input.unavailable()?;
                        continue;
                    };
                    if let Some(style) = sheet.style(at)? {
                        let format = style.format()?;
                        let number = format.number_format();
                        input.number(
                            n,
                            style.raw(),
                            crate::style::cell_format::raw::number_format_id(&number),
                            number.code().unwrap_or("General"),
                            number.is_date_time(),
                            plain,
                        )?;
                        continue;
                    }
                    Item::Number(n)
                },
                _ => Item::Missing,
            };
            input.item(item)?;
        }
    }
    Ok(input.finish()?)
}
