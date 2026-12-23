use super::{
    Budget, ChartDataSnapshot, DecodeError, DecodeErrorKind, DecodeOptions, DecodeReport,
    GRID_COLUMN_NAME_FIELD, GRID_ID_MAP_FIELD, GRID_ROW_FIELD, GRID_ROW_NAME_FIELD,
    GRID_VALUE_DATE_1_0_FIELD, GRID_VALUE_DATE_FIELD, GRID_VALUE_DURATION_FIELD, GRID_VALUE_FIELD,
    GridRows, LabelList, MODERN_CHART_EXTENSION_FIELD, MODERN_GRID_FIELD, WireValue, next_field,
    parse_unchecked_field, str,
};
use litchi_iwa_protos::buffa_chart_data_generated::LitchiIwaProjection as projection;

/// Decode a complete modern chart drawable and return borrowed rectangular
/// chart data.
pub fn decode_modern<'source>(
    source: &'source [u8],
    options: &DecodeOptions,
) -> Result<ChartDataSnapshot<'source>, DecodeError> {
    Ok(decode_modern_with_report(source, options)?.0)
}

/// Decode a complete modern chart drawable with aggregate accounting.
pub fn decode_modern_with_report<'source>(
    source: &'source [u8],
    options: &DecodeOptions,
) -> Result<(ChartDataSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(*options, source.len());
    let result = preflight_modern(source, &mut budget)
        .and_then(|strict| project_modern(strict, *options, &mut budget));
    match result {
        Ok(snapshot) => Ok((snapshot, budget.report)),
        Err(kind) => Err(budget.finish_error(kind)),
    }
}

/// Decode one modern `TSCH.ChartGridArchive` payload directly.
pub fn decode_grid<'source>(
    source: &'source [u8],
    options: &DecodeOptions,
) -> Result<ChartDataSnapshot<'source>, DecodeError> {
    Ok(decode_grid_with_report(source, options)?.0)
}

/// Decode one modern `TSCH.ChartGridArchive` payload with aggregate
/// accounting. This is useful to focused package readers that already own
/// the chart extension's selected grid span.
pub fn decode_grid_with_report<'source>(
    source: &'source [u8],
    options: &DecodeOptions,
) -> Result<(ChartDataSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(*options, source.len());
    let result = budget
        .root_message()
        .and_then(|()| preflight_grid(source, &mut budget, 1))
        .and_then(|strict| project_grid(strict, source, *options, &mut budget));
    match result {
        Ok(snapshot) => Ok((snapshot, budget.report)),
        Err(kind) => Err(budget.finish_error(kind)),
    }
}

#[derive(Debug, Clone, Copy)]
struct StrictModern<'source> {
    root_source: &'source [u8],
    chart_source: &'source [u8],
    grid: StrictGrid<'source>,
}

#[derive(Debug, Clone, Copy)]
struct StrictGrid<'source> {
    row_labels: LabelList<'source>,
    column_labels: LabelList<'source>,
    rows: GridRows<'source>,
}

fn preflight_modern<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<StrictModern<'source>, DecodeErrorKind> {
    budget.root_message()?;
    let mut extension = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, 1, budget)? {
        if field.number != MODERN_CHART_EXTENSION_FIELD {
            continue;
        }
        if extension.is_some() {
            return Err(DecodeErrorKind::DuplicateSingular(
                "TSCH.ChartDrawableArchive.unity",
            ));
        }
        extension = Some(field.length_delimited()?);
    }
    let chart_source = extension.ok_or(DecodeErrorKind::MissingRequired(
        "TSCH.ChartDrawableArchive.unity",
    ))?;
    budget.nested_message(chart_source.len(), 2)?;
    let mut chart_remaining = chart_source;
    let mut grid = None;
    while let Some(field) = next_field(&mut chart_remaining, 2, budget)? {
        if field.number != MODERN_GRID_FIELD {
            continue;
        }
        if grid.is_some() {
            return Err(DecodeErrorKind::DuplicateSingular("TSCH.ChartArchive.grid"));
        }
        let payload = field.length_delimited()?;
        budget.nested_message(payload.len(), 3)?;
        grid = Some(preflight_grid(payload, budget, 3)?);
    }
    let grid = grid.ok_or(DecodeErrorKind::MissingRequired("TSCH.ChartArchive.grid"))?;
    Ok(StrictModern {
        root_source: source,
        chart_source,
        grid,
    })
}

fn preflight_grid<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<StrictGrid<'source>, DecodeErrorKind> {
    budget.observe_depth(depth)?;
    let mut row_label_count = 0usize;
    let mut column_label_count = 0usize;
    let mut rows = 0usize;
    let mut row_value_count = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, depth, budget)? {
        match field.number {
            GRID_ROW_NAME_FIELD => {
                let bytes = field.length_delimited()?;
                budget.label(bytes.len(), "TSCH.ChartGridArchive.row_name")?;
                str::from_utf8(bytes).map_err(|_error| {
                    DecodeErrorKind::InvalidUtf8("TSCH.ChartGridArchive.row_name")
                })?;
                row_label_count = row_label_count
                    .checked_add(1)
                    .ok_or(DecodeErrorKind::NonCanonical("row label count overflow"))?;
            },
            GRID_COLUMN_NAME_FIELD => {
                let bytes = field.length_delimited()?;
                budget.label(bytes.len(), "TSCH.ChartGridArchive.column_name")?;
                str::from_utf8(bytes).map_err(|_error| {
                    DecodeErrorKind::InvalidUtf8("TSCH.ChartGridArchive.column_name")
                })?;
                column_label_count = column_label_count
                    .checked_add(1)
                    .ok_or(DecodeErrorKind::NonCanonical("column label count overflow"))?;
            },
            GRID_ROW_FIELD => {
                let payload = field.length_delimited()?;
                budget.nested_message(payload.len(), depth.saturating_add(1))?;
                let values = preflight_row(payload, budget, depth.saturating_add(1))?;
                if let Some(expected) = row_value_count {
                    if expected != values {
                        let observed_rows = rows
                            .checked_add(1)
                            .ok_or(DecodeErrorKind::NonCanonical("row count overflow"))?;
                        return Err(DecodeErrorKind::NonRectangular {
                            rows: observed_rows,
                            row_labels: row_label_count,
                            columns: values,
                            column_labels: column_label_count,
                        });
                    }
                } else {
                    row_value_count = Some(values);
                }
                rows = rows
                    .checked_add(1)
                    .ok_or(DecodeErrorKind::NonCanonical("row count overflow"))?;
            },
            GRID_ID_MAP_FIELD => {
                // The complete idMap subtree remains opaque. Its framing is
                // already validated as a length-delimited field; the native
                // id strings and indexes have no semantic role here.
                let _ = field.length_delimited()?;
            },
            _ => {},
        }
    }
    let columns = row_value_count.unwrap_or_default();
    if row_label_count == 0
        || column_label_count == 0
        || rows == 0
        || row_label_count != rows
        || column_label_count != columns
    {
        return Err(DecodeErrorKind::NonRectangular {
            rows,
            row_labels: row_label_count,
            columns,
            column_labels: column_label_count,
        });
    }
    let row_labels = LabelList::new(source, GRID_ROW_NAME_FIELD, row_label_count);
    let column_labels = LabelList::new(source, GRID_COLUMN_NAME_FIELD, column_label_count);
    let rows_view = GridRows {
        source,
        length: rows,
        columns,
    };
    Ok(StrictGrid {
        row_labels,
        column_labels,
        rows: rows_view,
    })
}

fn preflight_row(source: &[u8], budget: &mut Budget, depth: u32) -> Result<usize, DecodeErrorKind> {
    let mut values = 0usize;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, depth, budget)? {
        if field.number != GRID_VALUE_FIELD {
            continue;
        }
        let payload = field.length_delimited()?;
        budget.cell()?;
        budget.nested_message(payload.len(), depth.saturating_add(1))?;
        preflight_value(payload, budget, depth.saturating_add(1))?;
        values = values
            .checked_add(1)
            .ok_or(DecodeErrorKind::NonCanonical("value count overflow"))?;
    }
    Ok(values)
}

fn preflight_value(source: &[u8], budget: &mut Budget, depth: u32) -> Result<(), DecodeErrorKind> {
    budget.observe_depth(depth)?;
    let mut date_1_0 = false;
    let mut duration = false;
    let mut date = false;
    let mut numeric = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, depth, budget)? {
        match field.number {
            GRID_VALUE_FIELD => {
                if numeric {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSCH.GridValue.numeric_value",
                    ));
                }
                let raw = field.fixed64()?;
                let value = fixed64_to_f64(raw)?;
                if !value.is_finite() {
                    return Err(DecodeErrorKind::NonFiniteNumeric);
                }
                numeric = true;
            },
            GRID_VALUE_DATE_1_0_FIELD => {
                if date_1_0 {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSCH.GridValue.date_value_1_0",
                    ));
                }
                let _ = fixed64_to_f64(field.fixed64()?)?;
                date_1_0 = true;
            },
            GRID_VALUE_DURATION_FIELD => {
                if duration {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSCH.GridValue.duration_value",
                    ));
                }
                let _ = fixed64_to_f64(field.fixed64()?)?;
                duration = true;
            },
            GRID_VALUE_DATE_FIELD => {
                if date {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSCH.GridValue.date_value",
                    ));
                }
                let _ = fixed64_to_f64(field.fixed64()?)?;
                date = true;
            },
            _ => {},
        }
    }
    Ok(())
}

fn project_modern<'source>(
    strict: StrictModern<'source>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ChartDataSnapshot<'source>, DecodeErrorKind> {
    budget.buffa(strict.chart_source.len())?;
    let view: projection::ChartArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(strict.chart_source)
        .map_err(DecodeErrorKind::Wire)?;
    let projected_grid = view.grid;
    if !same_borrowed_bytes(projected_grid, Some(strict.grid.rows.source)) {
        return Err(DecodeErrorKind::Projection);
    }
    project_grid_values(strict.grid.rows.source, options, budget)?;
    Ok(ChartDataSnapshot {
        source: strict.root_source,
        grid_source: strict.grid.rows.source,
        row_labels: strict.grid.row_labels,
        column_labels: strict.grid.column_labels,
        rows: strict.grid.rows,
    })
}

fn project_grid<'source>(
    strict: StrictGrid<'source>,
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ChartDataSnapshot<'source>, DecodeErrorKind> {
    project_grid_values(strict.rows.source, options, budget)?;
    Ok(ChartDataSnapshot {
        source,
        grid_source: source,
        row_labels: strict.row_labels,
        column_labels: strict.column_labels,
        rows: strict.rows,
    })
}

fn project_grid_values(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(), DecodeErrorKind> {
    // This source walk is separate from strict preflight and is charged in
    // full before publishing a borrowed snapshot. Value payloads are charged
    // again below for the raw parity lookup alongside their Buffa view.
    budget.work(source.len())?;
    let mut remaining = source;
    while let Some(field) = parse_unchecked_field(&mut remaining)? {
        if field.number != GRID_ROW_FIELD {
            continue;
        }
        let WireValue::LengthDelimited(row_source) = field.value else {
            return Err(DecodeErrorKind::Projection);
        };
        let mut row_remaining = row_source;
        while let Some(value_field) = parse_unchecked_field(&mut row_remaining)? {
            if value_field.number != GRID_VALUE_FIELD {
                continue;
            }
            let WireValue::LengthDelimited(value_source) = value_field.value else {
                return Err(DecodeErrorKind::Projection);
            };
            budget.buffa(value_source.len())?;
            let view: projection::GridValueLazyView<'_> = options
                .buffa()
                .decode_lazy_view(value_source)
                .map_err(DecodeErrorKind::Wire)?;
            budget.work(value_source.len())?;
            if !same_float(view.numeric_value, read_unchecked_numeric(value_source)) {
                return Err(DecodeErrorKind::Projection);
            }
        }
    }
    Ok(())
}

pub(super) fn same_float(left: Option<f64>, right: Option<f64>) -> bool {
    left.map(f64::to_bits) == right.map(f64::to_bits)
}

fn same_borrowed_bytes(left: Option<&[u8]>, right: Option<&[u8]>) -> bool {
    match (left, right) {
        (Some(left), Some(right)) => left.as_ptr() == right.as_ptr() && left.len() == right.len(),
        (None, None) => true,
        _ => false,
    }
}

fn fixed64_to_f64(bytes: &[u8]) -> Result<f64, DecodeErrorKind> {
    let bytes: [u8; 8] = bytes
        .try_into()
        .map_err(|_error| DecodeErrorKind::Projection)?;
    Ok(f64::from_le_bytes(bytes))
}

pub(super) fn read_unchecked_numeric(source: &[u8]) -> Option<f64> {
    let mut remaining = source;
    while let Some(field) = parse_unchecked_field(&mut remaining).ok()? {
        if field.number != GRID_VALUE_FIELD {
            continue;
        }
        return match field.value {
            WireValue::Fixed64(bytes) => fixed64_to_f64(bytes).ok(),
            _ => None,
        };
    }
    None
}
