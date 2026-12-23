use super::{
    Budget, ChartMetadataFormat, ChartMetadataSnapshot, DecodeError, DecodeErrorKind,
    DecodeOptions, DecodeReport, LEGACY_CHART_MODEL_FIELD, LEGACY_CHART_TYPE_FIELD,
    LEGACY_COLUMN_NAME_FIELD, LEGACY_GRID_COLUMN_NAME, LEGACY_GRID_ROW_NAME,
    LEGACY_MODEL_GRID_FIELD, LEGACY_MODEL_INLINE_GRID_FIELD, LEGACY_NON_STYLE_FIELD,
    LEGACY_ROW_NAME_FIELD, LEGACY_VALUE_ROW_FIELD, LabelList, MODERN_CHART_TYPE_FIELD,
    MODERN_COLUMN_NAME_FIELD, MODERN_DEFAULT_DATA_FIELD, MODERN_EXTENSION_FIELD,
    MODERN_GRID_COLUMN_NAME, MODERN_GRID_FIELD, MODERN_GRID_ROW_FIELD, MODERN_GRID_ROW_NAME,
    MODERN_NON_STYLE_FIELD, MODERN_ROW_NAME_FIELD, MODERN_SERIES_DIRECTION_FIELD, NonZeroU64,
    SERIES_BY_COLUMN, next_field, preflight_reference, require_bool, require_int32, str,
};
use litchi_iwa_protos::buffa_chart_metadata_generated::LitchiIwaProjection as projection;

/// Decode modern chart metadata with an aggregate report.
pub fn decode_modern<'source>(
    source: &'source [u8],
    options: &DecodeOptions,
) -> Result<ChartMetadataSnapshot<'source>, DecodeError> {
    Ok(decode_modern_with_report(source, options)?.0)
}

/// Decode modern chart metadata and return complete aggregate accounting.
pub fn decode_modern_with_report<'source>(
    source: &'source [u8],
    options: &DecodeOptions,
) -> Result<(ChartMetadataSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(*options);
    let result = preflight_modern(source, &mut budget)
        .and_then(|strict| project_modern(strict, *options, &mut budget));
    match result {
        Ok(snapshot) => Ok((snapshot, budget.finish_success())),
        Err(kind) => Err(budget.finish_error(kind)),
    }
}

/// Decode legacy pre-UFF chart metadata.
pub fn decode_legacy<'source>(
    source: &'source [u8],
    options: &DecodeOptions,
) -> Result<ChartMetadataSnapshot<'source>, DecodeError> {
    Ok(decode_legacy_with_report(source, options)?.0)
}

/// Decode legacy pre-UFF chart metadata and return complete accounting.
pub fn decode_legacy_with_report<'source>(
    source: &'source [u8],
    options: &DecodeOptions,
) -> Result<(ChartMetadataSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(*options);
    let result = preflight_legacy(source, &mut budget)
        .and_then(|strict| project_legacy(strict, source, *options, &mut budget));
    match result {
        Ok(snapshot) => Ok((snapshot, budget.finish_success())),
        Err(kind) => Err(budget.finish_error(kind)),
    }
}

#[derive(Debug, Clone, Copy)]
struct StrictModern<'source> {
    series_by_column: bool,
    chart_type: i32,
    chart_type_present: bool,
    contains_default_data: Option<bool>,
    row_labels: LabelList<'source>,
    column_labels: LabelList<'source>,
    series_count: usize,
    non_style_ref: Option<NonZeroU64>,
    grid_source: Option<&'source [u8]>,
    chart_source: &'source [u8],
    root_source: &'source [u8],
}

#[derive(Debug, Clone, Copy)]
struct StrictLegacy<'source> {
    chart_type: i32,
    row_labels: LabelList<'source>,
    column_labels: LabelList<'source>,
    series_count: usize,
    non_style_ref: Option<NonZeroU64>,
    grid_source: Option<&'source [u8]>,
}

fn preflight_modern<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<StrictModern<'source>, DecodeErrorKind> {
    budget.root_message(source.len(), 1)?;
    let mut extension = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, 1, budget)? {
        if field.number != MODERN_EXTENSION_FIELD {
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
    let mut strict = preflight_modern_chart(chart_source, budget)?;
    strict.chart_source = chart_source;
    strict.root_source = source;
    Ok(strict)
}

fn preflight_modern_chart<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<StrictModern<'source>, DecodeErrorKind> {
    let mut chart_type = None;
    let mut contains_default_data = None;
    let mut series_by_column = false;
    let mut grid = None;
    let mut row_labels = LabelList::empty();
    let mut column_labels = LabelList::empty();
    let mut series_count = 0usize;
    let mut non_style_ref = None;
    let mut non_style_present = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, 2, budget)? {
        match field.number {
            MODERN_CHART_TYPE_FIELD => {
                if chart_type.is_some() {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSCH.ChartArchive.chart_type",
                    ));
                }
                chart_type = Some(require_int32(field.varint()?)?);
            },
            MODERN_SERIES_DIRECTION_FIELD => {
                // Any other wire shape reads as no direction, as before.
                if let Ok(direction) = field.varint() {
                    series_by_column = direction == SERIES_BY_COLUMN;
                }
            },
            MODERN_DEFAULT_DATA_FIELD => {
                if contains_default_data.is_some() {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSCH.ChartArchive.contains_default_data",
                    ));
                }
                contains_default_data = Some(require_bool(field.varint()?)?);
            },
            MODERN_GRID_FIELD => {
                if grid.is_some() {
                    return Err(DecodeErrorKind::DuplicateSingular("TSCH.ChartArchive.grid"));
                }
                let payload = field.length_delimited()?;
                budget.nested_message(payload.len(), 3)?;
                let strict = preflight_modern_grid(payload, budget)?;
                row_labels = strict.row_labels;
                column_labels = strict.column_labels;
                series_count = strict.series_count;
                grid = Some(payload);
            },
            MODERN_NON_STYLE_FIELD => {
                if non_style_present {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSCH.ChartArchive.chart_non_style",
                    ));
                }
                non_style_present = true;
                non_style_ref = preflight_reference(field.length_delimited()?, 3, budget)?;
            },
            _ => {},
        }
    }
    Ok(StrictModern {
        series_by_column,
        chart_type: chart_type.unwrap_or_default(),
        chart_type_present: chart_type.is_some(),
        contains_default_data,
        row_labels,
        column_labels,
        series_count,
        non_style_ref,
        grid_source: grid,
        chart_source: source,
        root_source: source,
    })
}

#[derive(Debug, Clone, Copy)]
struct StrictGrid<'source> {
    row_labels: LabelList<'source>,
    column_labels: LabelList<'source>,
    series_count: usize,
    grid_source: Option<&'source [u8]>,
}

fn preflight_modern_grid<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<StrictGrid<'source>, DecodeErrorKind> {
    let mut row_labels = 0usize;
    let mut column_labels = 0usize;
    let mut series_count = 0usize;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, 3, budget)? {
        match field.number {
            MODERN_ROW_NAME_FIELD => {
                let bytes = field.length_delimited()?;
                budget.label(bytes.len(), MODERN_GRID_ROW_NAME)?;
                str::from_utf8(bytes)
                    .map_err(|_error| DecodeErrorKind::InvalidUtf8(MODERN_GRID_ROW_NAME))?;
                row_labels = row_labels.saturating_add(1);
            },
            MODERN_COLUMN_NAME_FIELD => {
                let bytes = field.length_delimited()?;
                budget.label(bytes.len(), MODERN_GRID_COLUMN_NAME)?;
                str::from_utf8(bytes)
                    .map_err(|_error| DecodeErrorKind::InvalidUtf8(MODERN_GRID_COLUMN_NAME))?;
                column_labels = column_labels.saturating_add(1);
            },
            MODERN_GRID_ROW_FIELD => {
                let payload = field.length_delimited()?;
                series_count = series_count.saturating_add(1);
                budget.nested_message(payload.len(), 4)?;
            },
            _ => {},
        }
    }
    Ok(StrictGrid {
        row_labels: LabelList::new(source, MODERN_ROW_NAME_FIELD, row_labels),
        column_labels: LabelList::new(source, MODERN_COLUMN_NAME_FIELD, column_labels),
        series_count,
        grid_source: Some(source),
    })
}

fn preflight_legacy<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<StrictLegacy<'source>, DecodeErrorKind> {
    budget.root_message(source.len(), 1)?;
    let mut chart_model = None;
    let mut chart_type = None;
    let mut non_style_ref = None;
    let mut non_style_present = false;
    let mut row_labels = LabelList::empty();
    let mut column_labels = LabelList::empty();
    let mut grid_source = None;
    let mut series_count = 0usize;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, 1, budget)? {
        match field.number {
            LEGACY_CHART_MODEL_FIELD => {
                if chart_model.is_some() {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSCH.PreUFF.ChartInfoArchive.chart_model",
                    ));
                }
                let payload = field.length_delimited()?;
                budget.nested_message(payload.len(), 2)?;
                let model = preflight_legacy_model(payload, budget)?;
                row_labels = model.row_labels;
                column_labels = model.column_labels;
                series_count = model.series_count;
                grid_source = model.grid_source;
                chart_model = Some(payload);
            },
            LEGACY_CHART_TYPE_FIELD => {
                if chart_type.is_some() {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSCH.PreUFF.ChartInfoArchive.chart_type",
                    ));
                }
                chart_type = Some(require_int32(field.varint()?)?);
            },
            LEGACY_NON_STYLE_FIELD => {
                if non_style_present {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSCH.PreUFF.ChartInfoArchive.non_style",
                    ));
                }
                non_style_present = true;
                non_style_ref = preflight_reference(field.length_delimited()?, 2, budget)?;
            },
            _ => {},
        }
    }
    if chart_model.is_none() {
        return Err(DecodeErrorKind::MissingRequired(
            "TSCH.PreUFF.ChartInfoArchive.chart_model",
        ));
    }
    let chart_type = chart_type.ok_or(DecodeErrorKind::MissingRequired(
        "TSCH.PreUFF.ChartInfoArchive.chart_type",
    ))?;
    Ok(StrictLegacy {
        chart_type,
        row_labels,
        column_labels,
        series_count,
        non_style_ref,
        grid_source,
    })
}

fn preflight_legacy_model<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<StrictGrid<'source>, DecodeErrorKind> {
    let mut row_labels = LabelList::empty();
    let mut column_labels = LabelList::empty();
    let mut grid_source = None;
    let mut series_count = 0usize;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, 2, budget)? {
        match field.number {
            LEGACY_MODEL_GRID_FIELD => {
                let _ = field.length_delimited()?;
            },
            LEGACY_MODEL_INLINE_GRID_FIELD => {
                if grid_source.is_some() {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSCH.PreUFF.ChartModelArchive.inline_grid",
                    ));
                }
                let payload = field.length_delimited()?;
                budget.nested_message(payload.len(), 3)?;
                let grid = preflight_legacy_grid(payload, budget)?;
                row_labels = grid.row_labels;
                column_labels = grid.column_labels;
                series_count = grid.series_count;
                grid_source = Some(payload);
            },
            _ => {},
        }
    }
    Ok(StrictGrid {
        row_labels,
        column_labels,
        series_count,
        grid_source,
    })
}

fn preflight_legacy_grid<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<StrictGrid<'source>, DecodeErrorKind> {
    let mut row_labels = 0usize;
    let mut column_labels = 0usize;
    let mut series_count = 0usize;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, 3, budget)? {
        match field.number {
            1 => {
                require_int32(field.varint()?)?;
            },
            6 => {
                require_bool(field.varint()?)?;
            },
            LEGACY_ROW_NAME_FIELD => {
                let bytes = field.length_delimited()?;
                budget.label(bytes.len(), LEGACY_GRID_ROW_NAME)?;
                str::from_utf8(bytes)
                    .map_err(|_error| DecodeErrorKind::InvalidUtf8(LEGACY_GRID_ROW_NAME))?;
                row_labels = row_labels.saturating_add(1);
            },
            LEGACY_COLUMN_NAME_FIELD => {
                let bytes = field.length_delimited()?;
                budget.label(bytes.len(), LEGACY_GRID_COLUMN_NAME)?;
                str::from_utf8(bytes)
                    .map_err(|_error| DecodeErrorKind::InvalidUtf8(LEGACY_GRID_COLUMN_NAME))?;
                column_labels = column_labels.saturating_add(1);
            },
            LEGACY_VALUE_ROW_FIELD => {
                let payload = field.length_delimited()?;
                series_count = series_count.saturating_add(1);
                budget.nested_message(payload.len(), 4)?;
            },
            _ => {},
        }
    }
    Ok(StrictGrid {
        row_labels: LabelList::new(source, LEGACY_ROW_NAME_FIELD, row_labels),
        column_labels: LabelList::new(source, LEGACY_COLUMN_NAME_FIELD, column_labels),
        series_count,
        grid_source: Some(source),
    })
}

fn project_modern<'source>(
    strict: StrictModern<'source>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ChartMetadataSnapshot<'source>, DecodeErrorKind> {
    budget.buffa(strict.chart_source.len())?;
    let view: projection::ModernChartArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(strict.chart_source)
        .map_err(DecodeErrorKind::Wire)?;
    let projected_non_style = view
        .chart_non_style
        .get()
        .map_err(DecodeErrorKind::Wire)?
        .and_then(|reference| NonZeroU64::new(reference.identifier));
    if view.chart_type != strict.chart_type_present.then_some(strict.chart_type)
        || view.contains_default_data != strict.contains_default_data
        || !same_borrowed_bytes(view.grid, strict.grid_source)
        || projected_non_style != strict.non_style_ref
    {
        return Err(DecodeErrorKind::Projection);
    }
    Ok(ChartMetadataSnapshot {
        format: ChartMetadataFormat::Modern,
        chart_type: strict.chart_type,
        contains_default_data: strict.contains_default_data,
        row_labels: strict.row_labels,
        column_labels: strict.column_labels,
        series_count: strict.series_count,
        series_by_column: strict.series_by_column,
        non_style_ref: strict.non_style_ref,
        source: strict.root_source,
        grid_source: strict.grid_source,
    })
}

fn project_legacy<'source>(
    strict: StrictLegacy<'source>,
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ChartMetadataSnapshot<'source>, DecodeErrorKind> {
    budget.buffa(source.len())?;
    let view: projection::LegacyChartInfoArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeErrorKind::Wire)?;
    let model = view
        .chart_model
        .get()
        .map_err(DecodeErrorKind::Wire)?
        .ok_or(DecodeErrorKind::Projection)?;
    let projected_non_style = view
        .non_style
        .get()
        .map_err(DecodeErrorKind::Wire)?
        .and_then(|reference| NonZeroU64::new(reference.identifier));
    if view.chart_type != strict.chart_type
        || !same_borrowed_bytes(model.inline_grid, strict.grid_source)
        || projected_non_style != strict.non_style_ref
    {
        return Err(DecodeErrorKind::Projection);
    }
    Ok(ChartMetadataSnapshot {
        format: ChartMetadataFormat::Legacy,
        chart_type: strict.chart_type,
        contains_default_data: None,
        row_labels: strict.row_labels,
        column_labels: strict.column_labels,
        series_count: strict.series_count,
        series_by_column: false,
        non_style_ref: strict.non_style_ref,
        source,
        grid_source: strict.grid_source,
    })
}

/// Compare two source-backed payloads without walking the payload a second
/// time after strict preflight.  The generated lazy view must expose the
/// exact validated span, so pointer identity and length are the projection
/// parity check.
fn same_borrowed_bytes(left: Option<&[u8]>, right: Option<&[u8]>) -> bool {
    match (left, right) {
        (Some(left), Some(right)) => left.as_ptr() == right.as_ptr() && left.len() == right.len(),
        (None, None) => true,
        _ => false,
    }
}
