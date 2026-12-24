//! Cell ranges a chart takes its series, categories and names from.

use litchi_core::FileFormat;
use litchi_drawingml::chart::authoring::{Binding, Series};
use litchi_sheet::Rect;

use super::host::{Cells, Host, Stored};
use super::{ExpansionLedger, StageLedger, error, expanded_limit, staged_limit};
use crate::error::{Code, Error, Result};
use crate::format::chart::{self as shared, AddProps, ChartEdit};

fn range_cell_count(rect: &Rect) -> Option<(usize, usize, usize)> {
    let rows = usize::try_from(rect.end().0.saturating_sub(rect.start().row().get())).ok()?;
    let columns = usize::try_from(rect.end().1.saturating_sub(rect.start().column().get())).ok()?;
    let cells = rows.checked_mul(columns)?;
    Some((rows, columns, cells))
}

pub(super) fn admit_series_range(
    range: &str,
    key: &'static str,
    expanded: &mut ExpansionLedger,
    staged: &StageLedger,
) -> Result<()> {
    let range = range.trim();
    let rect = range
        .rsplit_once('!')
        .map_or(range, |(_, cells)| cells)
        .replace('$', "")
        .parse::<Rect>()
        .map_err(|_| {
            Error::new(Code::InvalidValue, "the series range is not an A1 range")
                .with_property_wire(key)
                .with_format(staged.format)
        })?;
    let (rows, columns, cells) = range_cell_count(&rect)
        .ok_or_else(|| expanded_limit(usize::MAX, expanded.maximum, expanded.format))?;
    if rows != 1 && columns != 1 {
        return Err(Error::new(
            Code::InvalidValue,
            "the series range is one row or one column",
        )
        .with_property_wire(key)
        .with_format(staged.format));
    }
    // Every selected cell contributes at least one byte to the rendered
    // numeric payload.  The exact rendered string and absolute reference are
    // charged again once the worksheet owner has been promoted.
    expanded.add(cells, key)?;
    staged.ensure(cells, key)?;
    Ok(())
}

pub(super) fn admit_data_range(
    range: &str,
    expanded: &mut ExpansionLedger,
    staged: &StageLedger,
) -> Result<()> {
    let range = range.trim();
    let rect = range
        .rsplit_once('!')
        .map_or(range, |(_, cells)| cells)
        .replace('$', "")
        .parse::<Rect>()
        .map_err(|_| {
            Error::new(Code::InvalidValue, "dataRange is not an A1 range")
                .with_property_wire("dataRange")
                .with_format(staged.format)
        })?;
    let (rows, columns, cells) = range_cell_count(&rect)
        .ok_or_else(|| expanded_limit(usize::MAX, expanded.maximum, expanded.format))?;
    if rows <= 1 || columns <= 1 {
        return Err(Error::new(
            Code::InvalidValue,
            "dataRange needs a header row, a category column and at least one value",
        )
        .with_property_wire("dataRange")
        .with_format(staged.format));
    }
    expanded.add(cells, "dataRange")?;
    let value_cells = rows
        .saturating_sub(1)
        .saturating_mul(columns.saturating_sub(1));
    let observed = value_cells
        .checked_mul(size_of::<f64>())
        .ok_or_else(|| staged_limit(usize::MAX, staged.maximum, staged.format))?;
    staged.ensure(observed, "dataRange")?;
    Ok(())
}

/// Read the values of a `series{N}.values` cell range (`Sheet1!B2:B13`,
/// `'My Data'!$C$1:$C$4` or `B2:B5` on the chart's sheet):
/// including the number format and the position of every blank cell.
pub(super) fn series_range(
    host: &dyn Host,
    range: &str,
    key: &'static str,
    staged: &mut StageLedger,
) -> Result<shared::RangeCache> {
    let format = host.format();
    let invalid =
        |message: &'static str| error(Code::InvalidValue, message, format).with_property_wire(key);
    let range = range.trim();
    let (sheet_name, cells) = match range.rsplit_once('!') {
        Some((name, cells)) => {
            let name = name.trim();
            let name = match name
                .strip_prefix('\'')
                .and_then(|name| name.strip_suffix('\''))
            {
                Some(quoted) => quoted.replace("''", "'"),
                None => name.to_owned(),
            };
            (Some(name), cells)
        },
        None => (None, range),
    };
    let rect = cells
        .replace('$', "")
        .parse::<Rect>()
        .map_err(|_| invalid("the series range is not an A1 range"))?;
    let (first_row, first_column) = (rect.start().row().get(), rect.start().column().get());
    let (last_row, last_column) = (
        rect.end().0.saturating_sub(1),
        rect.end().1.saturating_sub(1),
    );
    if first_row != last_row && first_column != last_column {
        return Err(invalid("the series range is one row or one column"));
    }
    range_cell_count(&rect)
        .ok_or_else(|| staged_limit(usize::MAX, staged.maximum, staged.format))?;
    let worksheet = host
        .sheet(sheet_name.as_deref())?
        .ok_or_else(|| invalid("the series range names no worksheet"))?;
    cache(
        worksheet.as_ref(),
        format,
        (first_row, first_column),
        (last_row, last_column),
        key,
        staged,
    )
}

fn cache(
    worksheet: &dyn Cells,
    format: FileFormat,
    (first_row, first_column): (u32, u32),
    (last_row, last_column): (u32, u32),
    key: &'static str,
    staged: &mut StageLedger,
) -> Result<shared::RangeCache> {
    let mut cache = shared::RangeCache::default();
    let mut numeric = true;
    for row in first_row..=last_row {
        for col in first_column..=last_column {
            let stored = worksheet.stored(row, col)?;
            let date = matches!(stored, Stored::Date(_));
            let point = match stored {
                Stored::Empty => String::new(),
                Stored::Date(Some(serial)) => serial.to_string(),
                Stored::Date(None) => {
                    return Err(
                        error(Code::InvalidValue, "invalid date in chart range", format)
                            .with_property_wire(key),
                    );
                },
                stored if key == "categories" => {
                    let (label, n) = cell_value(stored, staged)?;
                    numeric &= label.is_none();
                    label
                        .or_else(|| n.map(|v| v.to_string()))
                        .unwrap_or_default()
                },
                stored => match cell_number(&stored) {
                    Some(n) if n.is_finite() => n.to_string(),
                    _ if matches!(key, "values" | "bubbleSizeRef") => {
                        return Err(error(
                            Code::InvalidValue,
                            "expected numeric series data",
                            format,
                        )
                        .with_property_wire(key));
                    },
                    _ => "0".into(),
                },
            };
            let mut code = if point.is_empty() {
                String::new()
            } else {
                worksheet.format_code(row, col)?
            };
            if date && (code.is_empty() || code == "General") {
                code = "yyyy-mm-dd".into();
            }
            staged.add(
                point.len() + code.len() + usize::from(!cache.points.is_empty()),
                key,
            )?;
            cache.points.push(point);
            cache.formats.push(code);
        }
    }
    if !numeric {
        cache.formats.clear();
    }
    let column = |index: u32| litchi_drawingml::chart::authoring::column_name(index as usize);
    let reference = if first_row == last_row && first_column == last_column {
        format!(
            "{}!${}${}",
            quote_sheet(worksheet.name()),
            column(first_column),
            first_row + 1
        )
    } else {
        format!(
            "{}!${}${}:${}${}",
            quote_sheet(worksheet.name()),
            column(first_column),
            first_row + 1,
            column(last_column),
            last_row + 1
        )
    };
    staged.add(reference.len(), key)?;
    cache.formula = Some(reference);
    Ok(cache)
}

/// Read `Sheet!A1:E13`: series names in the first row, categories in the
/// first column, values below; the chart refers to these cells.
pub(super) fn read_range(
    host: &dyn Host,
    range: &str,
    props: &mut AddProps,
    staged: &mut StageLedger,
    edits: &mut ChartEdit,
) -> Result<Binding> {
    let format = host.format();
    let invalid = |message: &'static str| {
        error(Code::InvalidValue, message, format).with_property_wire("dataRange")
    };
    let range = range.trim();
    let (sheet_name, cells) = match range.rsplit_once('!') {
        Some((name, cells)) => (Some(name.trim_matches('\'').replace("''", "'")), cells),
        None => (None, range),
    };
    let rect = cells
        .replace('$', "")
        .parse::<Rect>()
        .map_err(|_| invalid("dataRange is not an A1 range"))?;
    let worksheet = host
        .sheet(sheet_name.as_deref())?
        .ok_or_else(|| invalid("dataRange names no worksheet"))?;
    let (first_row, first_column) = (rect.start().row().get(), rect.start().column().get());
    // `end` is exclusive.
    let (last_row, last_column) = (
        rect.end().0.saturating_sub(1),
        rect.end().1.saturating_sub(1),
    );
    if last_row <= first_row || last_column <= first_column {
        return Err(invalid(
            "dataRange needs a header row, a category column and at least one value",
        ));
    }
    let (rows, columns, _) = range_cell_count(&rect)
        .ok_or_else(|| staged_limit(usize::MAX, staged.maximum, staged.format))?;
    let value_cells = rows
        .saturating_sub(1)
        .saturating_mul(columns.saturating_sub(1));
    let minimum_values = value_cells
        .checked_mul(size_of::<f64>())
        .ok_or_else(|| staged_limit(usize::MAX, staged.maximum, staged.format))?;
    staged.ensure(minimum_values, "dataRange")?;
    let cell =
        |row: u32, column: u32, staged: &StageLedger| -> Result<(Option<String>, Option<f64>)> {
            cell_value(worksheet.stored(row, column)?, staged)
        };
    let column_cache = |col, key, staged: &mut StageLedger| {
        cache(
            worksheet.as_ref(),
            format,
            (first_row + 1, col),
            (last_row, col),
            key,
            staged,
        )
    };
    let categories = if props.categories.is_none() {
        Some(column_cache(first_column, "categories", staged)?)
    } else {
        None
    };
    let classic = props.variant.is_none_or(|v| {
        !v.kind.is_extended()
            && !matches!(
                v.kind,
                litchi_drawingml::chart::authoring::Kind::Scatter
                    | litchi_drawingml::chart::authoring::Kind::Bubble
            )
    });
    let mut series = Vec::new();
    for column in first_column + 1..=last_column {
        let (header, value) = cell(first_row, column, staged)?;
        let name = header
            .or_else(|| value.map(|value| value.to_string()))
            .unwrap_or_else(|| format!("Series {}", column - first_column));
        staged.add(name.len(), "dataRange")?;
        let cache = column_cache(column, "dataRange", staged)?;
        let index = column - first_column - 1;
        staged.add(cache.points.len() * size_of::<f64>(), "dataRange")?;
        series.push(Series::new(name, cache.numbers("dataRange")?));
        if classic {
            if cache.points.iter().any(String::is_empty)
                || cache
                    .formats
                    .iter()
                    .any(|c| !c.is_empty() && c != "General")
            {
                edits.source(index, "dataRange", cache);
            }
            if let Some(labels) = &categories
                && (!labels.formats.is_empty() || labels.points.iter().any(String::is_empty))
            {
                edits.source(index, "categories", labels.clone());
            }
        }
    }
    if let Some(cache) = categories {
        props.categories = Some(cache.points);
    }
    props.data = Some(series);
    let sheet_name = worksheet.name().to_owned();
    staged.add(sheet_name.len(), "dataRange")?;
    Ok(Binding::Sheet {
        sheet: sheet_name,
        row: first_row as usize,
        column: first_column as usize,
    })
}

/// Whether a series value is a cell range (`Sheet1!B2:B5`, `B2:B5`), as
/// the shared admission tells one from inline values.
pub(super) fn is_range(text: &str) -> bool {
    let text = text.trim();
    if text.contains('!') {
        return true;
    }
    let mut cells = text.split(':');
    let cell = |part: Option<&str>| {
        part.is_some_and(|part| {
            let part = part.trim().replace('$', "");
            let letters = part.bytes().take_while(u8::is_ascii_alphabetic).count();
            letters > 0
                && part.len() > letters
                && part.bytes().skip(letters).all(|byte| byte.is_ascii_digit())
        })
    };
    cell(cells.next()) && cell(cells.next()) && cells.next().is_none()
}

/// A sheet name in a formula reference: quoted unless it is a plain name.
fn quote_sheet(name: &str) -> String {
    let plain = name
        .chars()
        .next()
        .is_some_and(|first| first.is_alphabetic() || first == '_')
        && name
            .chars()
            .all(|c| c.is_alphanumeric() || c == '_' || c == '.');
    if plain {
        name.to_owned()
    } else {
        format!("'{}'", name.replace('\'', "''"))
    }
}

fn cell_number(value: &Stored) -> Option<f64> {
    match value {
        Stored::Number(number) => Some(*number),
        Stored::Text(text) => text.trim().parse().ok(),
        _ => None,
    }
}

fn cell_value(value: Stored, staged: &StageLedger) -> Result<(Option<String>, Option<f64>)> {
    match value {
        Stored::Number(number) => Ok((None, Some(number))),
        Stored::Text(text) => {
            staged.ensure(text.len(), "dataRange")?;
            let number = text.trim().parse().ok();
            Ok((Some(text), number))
        },
        Stored::Bool(value) => {
            let text = if value { "TRUE" } else { "FALSE" };
            staged.ensure(text.len(), "dataRange")?;
            Ok((Some(text.to_owned()), None))
        },
        _ => Ok((None, None)),
    }
}
