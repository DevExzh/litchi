use super::{
    AxisValueBound, AxisValueBounds, AxisValueSettings, AxisValueSettingsSnapshot, AxisValueSteps,
    Budget, CHART_AXIS_VALUE_DECADES_FIELD, CHART_AXIS_VALUE_MAJOR_STEPS_FIELD,
    CHART_AXIS_VALUE_MAXIMUM_FIELD, CHART_AXIS_VALUE_MINIMUM_FIELD,
    CHART_AXIS_VALUE_MINOR_STEPS_FIELD, CHART_AXIS_VALUE_SCALE_FIELD, DecodeError, DecodeErrorKind,
    DecodeOptions, DecodeReport, FieldSpan, ParseItem, ROOT_DEPTH, Scale, SpanIndex,
    ValueAxisSemanticError, check_decode_report_limits, next_strict_field, parse_strict_field,
    require_canonical_f64, require_canonical_i32, validate_decode_input,
};
use litchi_iwa_protos::buffa_keynote_chart_axis_value_settings_generated::LitchiIwaProjection as projection;

/// Decode one generated chart-axis extension.
pub fn decode_axis_value_settings<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<AxisValueSettingsSnapshot<'source>, DecodeError> {
    Ok(decode_axis_value_settings_with_report(source, options)?.0)
}

/// Decode one generated chart-axis extension and return exact accounting.
pub fn decode_axis_value_settings_with_report<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(AxisValueSettingsSnapshot<'source>, DecodeReport), DecodeError> {
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let snapshot = decode_with_budget(source, options, &mut budget)?;
    let report = budget.report();
    check_decode_report_limits(report, options)?;
    Ok((snapshot, report))
}

/// Compatibility spelling for callers that refer to the generated extension.
pub fn decode_axis_value_settings_extension<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<AxisValueSettingsSnapshot<'source>, DecodeError> {
    decode_axis_value_settings(source, options)
}

pub(super) fn decode_with_budget<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<AxisValueSettingsSnapshot<'source>, DecodeError> {
    budget.message(source.len(), ROOT_DEPTH)?;
    let (strict, index) = preflight_axis_value_settings(source, budget)?;
    // The strict pass bounds every subtree before the generated borrowed view
    // is touched. Charge its source walk against the same budget.
    budget.buffa(source.len())?;
    let view: projection::ChartAxisValueSettingsArchiveView<'source> = options
        .buffa()
        .decode_view(source)
        .map_err(DecodeError::from)?;
    let projected_maximum = view
        .tschchartaxisdefaultusermax
        .as_option()
        .and_then(|number| number.number_archive);
    let projected_minimum = view
        .tschchartaxisdefaultusermin
        .as_option()
        .and_then(|number| number.number_archive);
    if view.tschchartaxisvaluenumberofdecades != strict.decades
        || view.tschchartaxisvaluenumberofmajorgridlines != strict.major_native
        || view.tschchartaxisvaluenumberofminorgridlines != strict.minor_native
        || view.tschchartaxisvaluescale != strict.scale_native
        || projected_maximum != strict.maximum
        || projected_minimum != strict.minimum
    {
        return Err(DecodeError::projection());
    }
    Ok(AxisValueSettingsSnapshot {
        settings: strict.settings,
        decades: strict.decades,
        scale_present: strict.scale_native.is_some(),
        raw: source,
        index,
    })
}

#[derive(Clone, Copy, Debug)]
struct StrictSnapshot {
    settings: AxisValueSettings,
    decades: Option<i32>,
    major_native: Option<i32>,
    minor_native: Option<i32>,
    scale_native: Option<i32>,
    minimum: Option<f64>,
    maximum: Option<f64>,
}

fn preflight_axis_value_settings(
    source: &[u8],
    budget: &mut Budget,
) -> Result<(StrictSnapshot, SpanIndex), DecodeError> {
    let mut index = SpanIndex::EMPTY;
    let mut decades = None;
    let mut major_native = None;
    let mut minor_native = None;
    let mut scale_native = None;
    let mut minimum = None;
    let mut maximum = None;
    let mut remaining = source;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = next_strict_field(&mut remaining, source, budget, ROOT_DEPTH)?;
        let end = source.len() - remaining.len();
        let Some(field) = item else {
            return Err(DecodeError::projection());
        };
        let slot = selected_slot(field.number);
        if let Some(slot) = slot {
            let mut span = FieldSpan {
                number: field.number,
                start,
                end,
                value_start: field.value_start,
                value_end: field.value_end,
                nested_inner_start: 0,
                nested_inner_end: 0,
                nested_fields: 1,
                nested_max_depth: ROOT_DEPTH,
            };
            match field.number {
                CHART_AXIS_VALUE_DECADES_FIELD => {
                    let value = require_canonical_i32(field.varint()?, "decades")?;
                    index.set(slot, span)?;
                    decades = Some(value);
                },
                CHART_AXIS_VALUE_MAJOR_STEPS_FIELD => {
                    let value = require_canonical_i32(field.varint()?, "major steps")?;
                    if value <= 0 {
                        return Err(DecodeError::invalid_step("major"));
                    }
                    index.set(slot, span)?;
                    major_native = Some(value);
                },
                CHART_AXIS_VALUE_MINOR_STEPS_FIELD => {
                    let value = require_canonical_i32(field.varint()?, "minor steps")?;
                    if value < 0 {
                        return Err(DecodeError::invalid_step("minor"));
                    }
                    index.set(slot, span)?;
                    minor_native = Some(value);
                },
                CHART_AXIS_VALUE_SCALE_FIELD => {
                    let value = require_canonical_i32(field.varint()?, "scale")?;
                    index.set(slot, span)?;
                    scale_native = Some(value);
                },
                CHART_AXIS_VALUE_MAXIMUM_FIELD | CHART_AXIS_VALUE_MINIMUM_FIELD => {
                    let nested = field.length_delimited()?;
                    let number = parse_number_archive(nested, budget, ROOT_DEPTH + 1)?;
                    span.nested_inner_start = number.inner_start;
                    span.nested_inner_end = number.inner_end;
                    span.nested_fields = number.fields;
                    span.nested_max_depth = number.max_depth;
                    span.nested_max_depth = number.max_depth;
                    index.set(slot, span)?;
                    if field.number == CHART_AXIS_VALUE_MAXIMUM_FIELD {
                        maximum = Some(number.value);
                    } else {
                        minimum = Some(number.value);
                    }
                },
                _ => return Err(DecodeError::projection()),
            }
        } else {
            // `field` has already been consumed recursively for groups, so
            // unknown fields and their descendants are fully budgeted while
            // their raw span remains caller-owned.
            let _ = (start, end);
            index.unselected_max_depth = index.unselected_max_depth.max(field.subtree_max_depth);
        }
    }
    if let (Some(minimum), Some(maximum)) = (minimum, maximum)
        && minimum > maximum
    {
        return Err(DecodeError {
            kind: DecodeErrorKind::InvertedBounds,
        });
    }
    let bounds = AxisValueBounds::new(minimum.map(AxisValueBound), maximum.map(AxisValueBound))
        .map_err(|error| match error {
            ValueAxisSemanticError::InvertedBounds => DecodeError {
                kind: DecodeErrorKind::InvertedBounds,
            },
            ValueAxisSemanticError::NonFiniteBound => DecodeError::nonfinite("bound"),
            _ => DecodeError::projection(),
        })?;
    let steps = AxisValueSteps::new(
        major_native.map(|value| value as u32),
        minor_native.map(|value| value as u32),
    )
    .map_err(|error| match error {
        ValueAxisSemanticError::MajorStepsZero | ValueAxisSemanticError::MajorStepsOutOfRange => {
            DecodeError::invalid_step("major")
        },
        ValueAxisSemanticError::MinorStepsOutOfRange => DecodeError::invalid_step("minor"),
        _ => DecodeError::projection(),
    })?;
    let settings = AxisValueSettings::new(
        bounds,
        steps,
        scale_native.map_or(Scale::Linear, Scale::from_native),
    );
    index.total_fields = budget.fields;
    index.max_depth = budget.max_depth;
    Ok((
        StrictSnapshot {
            settings,
            decades,
            major_native,
            minor_native,
            scale_native,
            minimum,
            maximum,
        },
        index,
    ))
}

#[derive(Clone, Copy, Debug)]
struct NumberArchive {
    value: f64,
    inner_start: usize,
    inner_end: usize,
    fields: usize,
    max_depth: u32,
}

fn parse_number_archive(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<NumberArchive, DecodeError> {
    budget.message(source.len(), depth)?;
    let mut remaining = source;
    let mut value = None;
    let mut inner_start = 0usize;
    let mut inner_end = 0usize;
    let before = budget.fields;
    let depth_before = budget.max_depth;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let Some(item) = parse_strict_field(&mut remaining, source, budget, depth)? else {
            break;
        };
        let end = source.len() - remaining.len();
        let ParseItem::Field(field) = item else {
            return Err(buffa::DecodeError::InvalidEndGroup(0).into());
        };
        if field.number != 1 {
            continue;
        }
        if value.is_some() {
            return Err(DecodeError::duplicate(
                "TSCH.ChartsNSNumberDoubleArchive.number_archive",
            ));
        }
        let bytes = field.fixed64()?;
        let bits = bytes
            .try_into()
            .map(u64::from_le_bytes)
            .map_err(|_error| DecodeError::projection())?;
        let decoded =
            require_canonical_f64(bits, "TSCH.ChartsNSNumberDoubleArchive.number_archive")?;
        value = Some(decoded);
        inner_start = start;
        inner_end = end;
    }
    let value = value
        .ok_or_else(|| DecodeError::missing("TSCH.ChartsNSNumberDoubleArchive.number_archive"))?;
    Ok(NumberArchive {
        value,
        inner_start,
        inner_end,
        fields: budget
            .fields
            .checked_sub(before)
            .ok_or_else(DecodeError::projection)?,
        max_depth: budget.max_depth.max(depth_before),
    })
}

pub(super) fn selected_slot(number: u32) -> Option<usize> {
    match number {
        CHART_AXIS_VALUE_DECADES_FIELD => Some(0),
        CHART_AXIS_VALUE_MAJOR_STEPS_FIELD => Some(1),
        CHART_AXIS_VALUE_MINOR_STEPS_FIELD => Some(2),
        CHART_AXIS_VALUE_SCALE_FIELD => Some(3),
        CHART_AXIS_VALUE_MAXIMUM_FIELD => Some(4),
        CHART_AXIS_VALUE_MINIMUM_FIELD => Some(5),
        _ => None,
    }
}

pub(super) const INDEX_FIELD_COUNT: usize = 6;

pub(super) fn selected_field_name(slot: usize) -> &'static str {
    match slot {
        0 => "TSCH.Generated.ChartAxisNonStyleArchive.tschchartaxisvaluenumberofdecades",
        1 => "TSCH.Generated.ChartAxisNonStyleArchive.tschchartaxisvaluenumberofmajorgridlines",
        2 => "TSCH.Generated.ChartAxisNonStyleArchive.tschchartaxisvaluenumberofminorgridlines",
        3 => "TSCH.Generated.ChartAxisNonStyleArchive.tschchartaxisvaluescale",
        4 => "TSCH.Generated.ChartAxisNonStyleArchive.tschchartaxisdefaultusermax",
        5 => "TSCH.Generated.ChartAxisNonStyleArchive.tschchartaxisdefaultusermin",
        _ => "TSCH.Generated.ChartAxisNonStyleArchive.unknown",
    }
}
