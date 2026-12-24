use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, DecodeReport, FilterSetSnapshot,
    FormulaOwnerDependenciesSnapshot, HiddenStateExtentSnapshot, HiddenStateFormulaOwnerSnapshot,
    HiddenStatesOwnerSnapshot, MAX_CONSTRUCTED_STATES, RowOrColumnStateSnapshot, TableInfoSnapshot,
    TableModelSnapshot, cross_check_extent, cross_check_filter_set,
    cross_check_formula_owner_dependencies, cross_check_hidden_state_formula_owner,
    cross_check_owner, cross_check_row_state, cross_check_table_info, cross_check_table_model,
    parse_extent, parse_filter_set, parse_formula_owner_dependencies,
    parse_hidden_state_formula_owner, parse_owner, parse_row_state, parse_table_info,
    parse_table_model, validate_input,
};
use litchi_iwa_protos as proto;

/// Decode a table-info hidden-state projection.
pub fn decode_table_info(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableInfoSnapshot, DecodeError> {
    Ok(decode_table_info_with_report(source, options)?.0)
}

/// Decode table-info and return strict resource accounting.
pub fn decode_table_info_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableInfoSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(options);
    validate_input(source, options)?;
    let parsed = parse_table_info(source, options, &mut budget)?;
    cross_check_table_info(source, &parsed, options)?;
    Ok((parsed.snapshot, budget.report(source.len(), source.len())))
}

/// Decode a table-model hidden-state projection.
pub fn decode_table_model(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableModelSnapshot, DecodeError> {
    Ok(decode_table_model_with_report(source, options)?.0)
}

/// Decode table-model hidden-state fields and return strict resource accounting.
pub fn decode_table_model_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableModelSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(options);
    validate_input(source, options)?;
    let parsed = parse_table_model(source, options, &mut budget)?;
    cross_check_table_model(source, &parsed, options)?;
    Ok((parsed.snapshot, budget.report(source.len(), source.len())))
}

/// Decode one hidden-state owner and all bounded nested extents/states.
pub fn decode_hidden_states_owner(
    source: &[u8],
    options: DecodeOptions,
) -> Result<HiddenStatesOwnerSnapshot, DecodeError> {
    Ok(decode_hidden_states_owner_with_report(source, options)?.0)
}

/// Decode one hidden-state owner and return strict resource accounting.
pub fn decode_hidden_states_owner_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(HiddenStatesOwnerSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(options);
    validate_input(source, options)?;
    let parsed = parse_owner(source, options, &mut budget, 1)?;
    cross_check_owner(source, &parsed, options)?;
    Ok((parsed.snapshot, budget.report(source.len(), source.len())))
}

/// Decode one extent independently. Repeated state records are bounded and
/// owned by the returned semantic snapshot rather than a generated view.
pub fn decode_hidden_state_extent(
    source: &[u8],
    options: DecodeOptions,
) -> Result<HiddenStateExtentSnapshot, DecodeError> {
    Ok(decode_hidden_state_extent_with_report(source, options)?.0)
}

/// Decode one extent and return strict resource accounting.
pub fn decode_hidden_state_extent_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(HiddenStateExtentSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(options);
    validate_input(source, options)?;
    let parsed = parse_extent(source, options, &mut budget, 1)?;
    cross_check_extent(source, &parsed, options)?;
    Ok((parsed.snapshot, budget.report(source.len(), source.len())))
}

/// Decode one row/column state record.
pub fn decode_row_or_column_state(
    source: &[u8],
    options: DecodeOptions,
) -> Result<RowOrColumnStateSnapshot, DecodeError> {
    Ok(decode_row_or_column_state_with_report(source, options)?.0)
}

/// Decode one row/column state and return strict resource accounting.
pub fn decode_row_or_column_state_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(RowOrColumnStateSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(options);
    validate_input(source, options)?;
    let parsed = parse_row_state(source, options, &mut budget, 1)?;
    cross_check_row_state(source, &parsed, options)?;
    Ok((parsed.snapshot, budget.report(source.len(), source.len())))
}

/// Qualify the current Pages column/row UID-map object through the existing
/// strict physical-sort codec.  This adapter intentionally accepts the
/// audited codec's finite policy rather than inventing a second collection
/// implementation here.
pub fn qualify_column_row_uid_map(
    source: &[u8],
    column_count: usize,
    row_count: usize,
    options: proto::numbers_table_physical_sort_codec::DecodeOptions,
) -> Result<proto::numbers_table_physical_sort_codec::ColumnRowUidMapSnapshot, DecodeError> {
    Ok(qualify_column_row_uid_map_with_report(source, column_count, row_count, options)?.0)
}

/// Qualify a UID map and merge the child codec's bounded traversal report.
pub fn qualify_column_row_uid_map_with_report(
    source: &[u8],
    column_count: usize,
    row_count: usize,
    options: proto::numbers_table_physical_sort_codec::DecodeOptions,
) -> Result<
    (
        proto::numbers_table_physical_sort_codec::ColumnRowUidMapSnapshot,
        DecodeReport,
    ),
    DecodeError,
> {
    let local_options = DecodeOptions::new(
        options.max_message_bytes(),
        options.max_output_bytes().max(1),
        options.max_fields(),
        options.max_work_bytes(),
        options.recursion_limit(),
        options
            .max_records()
            .max(options.max_elements())
            .min(MAX_CONSTRUCTED_STATES),
    )
    .with_max_allocations(usize::MAX)
    .with_max_retained_bytes(usize::MAX)
    .with_max_scratch_bytes(options.max_scratch_bytes());
    let mut budget = Budget::new(local_options);
    validate_input(source, local_options)?;
    let (snapshot, child_report) =
        proto::numbers_table_physical_sort_codec::decode_column_row_uid_map(
            source,
            column_count,
            row_count,
            options,
        )
        .map_err(map_uid_map_error)?;
    budget.merge_uid_map_report(child_report)?;
    Ok((snapshot, budget.report(source.len(), source.len())))
}

/// Qualify a type-4008 formula-dependency object through the existing strict
/// dependency codec and return only its selected identity edges.
pub fn decode_formula_owner_dependencies(
    source: &[u8],
    options: DecodeOptions,
) -> Result<FormulaOwnerDependenciesSnapshot, DecodeError> {
    Ok(decode_formula_owner_dependencies_with_report(source, options)?.0)
}

/// Strictly qualify a formula-dependency object and return aggregate counts.
pub fn decode_formula_owner_dependencies_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(FormulaOwnerDependenciesSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(options);
    validate_input(source, options)?;
    let parsed = parse_formula_owner_dependencies(source, options, &mut budget, 1)?;
    cross_check_formula_owner_dependencies(source, &parsed, options)?;
    // The dependency codec owns the repeated dependency closure. Run it after
    // this bounded identity pass so a Pages router cannot silently fall back
    // to a complete generated message for ownership discovery.
    let (_dependency_snapshot, dependency_report) =
        proto::numbers_table_cell_dependency_codec::decode_formula_owner_dependencies_with_report(
            source,
            dependency_options(options),
        )
        .map_err(map_dependency_error)?;
    budget.merge_dependency_report(dependency_report)?;
    Ok((parsed, budget.report(source.len(), source.len())))
}

/// Decode one type-6204 hidden-state formula-owner object.
pub fn decode_hidden_state_formula_owner(
    source: &[u8],
    options: DecodeOptions,
) -> Result<HiddenStateFormulaOwnerSnapshot, DecodeError> {
    Ok(decode_hidden_state_formula_owner_with_report(source, options)?.0)
}

/// Decode one type-6204 hidden-state formula-owner object with accounting.
pub fn decode_hidden_state_formula_owner_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(HiddenStateFormulaOwnerSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(options);
    validate_input(source, options)?;
    let parsed = parse_hidden_state_formula_owner(source, options, &mut budget, 1)?;
    cross_check_hidden_state_formula_owner(source, &parsed, options)?;
    Ok((parsed, budget.report(source.len(), source.len())))
}

/// Decode one type-6220 filter-set object. Rule collections are structurally
/// scanned and the selected offsets are streamed into a bounded owned vector.
pub fn decode_filter_set(
    source: &[u8],
    options: DecodeOptions,
) -> Result<FilterSetSnapshot, DecodeError> {
    Ok(decode_filter_set_with_report(source, options)?.0)
}

/// Decode one type-6220 filter-set object with accounting.
pub fn decode_filter_set_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(FilterSetSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(options);
    validate_input(source, options)?;
    let parsed = parse_filter_set(source, options, &mut budget, 1)?;
    cross_check_filter_set(source, &parsed, options)?;
    Ok((parsed, budget.report(source.len(), source.len())))
}

fn dependency_options(
    options: DecodeOptions,
) -> proto::numbers_table_cell_storage_codec::DecodeOptions {
    proto::numbers_table_cell_storage_codec::DecodeOptions::new(
        options.max_input_bytes,
        options.max_fields,
        options.max_work_bytes,
        options.recursion_limit,
        options.max_states,
        options.max_input_bytes,
    )
}

fn map_dependency_error(
    error: proto::numbers_table_cell_dependency_codec::DecodeError,
) -> DecodeError {
    let Some(limit) = error.resource_limit() else {
        return DecodeError::invalid("formula-dependency strict codec rejected payload");
    };
    match limit {
        proto::numbers_table_cell_dependency_codec::DecodeLimit::Bytes { observed, maximum } => {
            DecodeError::limit(DecodeLimit::InputBytes { observed, maximum })
        },
        proto::numbers_table_cell_dependency_codec::DecodeLimit::References {
            observed,
            maximum,
        } => DecodeError::limit(DecodeLimit::States { observed, maximum }),
        proto::numbers_table_cell_dependency_codec::DecodeLimit::Text { observed, maximum } => {
            DecodeError::limit(DecodeLimit::RetainedBytes { observed, maximum })
        },
        proto::numbers_table_cell_dependency_codec::DecodeLimit::Fields { observed, maximum } => {
            DecodeError::limit(DecodeLimit::Fields { observed, maximum })
        },
        proto::numbers_table_cell_dependency_codec::DecodeLimit::Work { observed, maximum } => {
            DecodeError::limit(DecodeLimit::WorkBytes { observed, maximum })
        },
        proto::numbers_table_cell_dependency_codec::DecodeLimit::Nesting { observed, maximum } => {
            DecodeError::limit(DecodeLimit::Nesting { observed, maximum })
        },
        proto::numbers_table_cell_dependency_codec::DecodeLimit::Allocation { requested } => {
            DecodeError::allocation(requested)
        },
        proto::numbers_table_cell_dependency_codec::DecodeLimit::Retained { observed, maximum } => {
            DecodeError::limit(DecodeLimit::RetainedBytes { observed, maximum })
        },
        // The dependency limit is non-exhaustive outside the schema crate.
        // Map new variants explicitly when the dependency codec moves here.
        _ => DecodeError::invalid("formula-dependency strict codec rejected payload"),
    }
}

fn map_uid_map_error(error: proto::numbers_table_physical_sort_codec::DecodeError) -> DecodeError {
    let Some(limit) = error.resource_limit() else {
        return DecodeError::invalid("column/row UID-map strict codec rejected payload");
    };
    match limit {
        proto::numbers_table_physical_sort_codec::DecodeLimit::Bytes { observed, maximum } => {
            DecodeError::limit(DecodeLimit::InputBytes { observed, maximum })
        },
        proto::numbers_table_physical_sort_codec::DecodeLimit::Fields { observed, maximum } => {
            DecodeError::limit(DecodeLimit::Fields { observed, maximum })
        },
        proto::numbers_table_physical_sort_codec::DecodeLimit::Work { observed, maximum } => {
            DecodeError::limit(DecodeLimit::WorkBytes { observed, maximum })
        },
        proto::numbers_table_physical_sort_codec::DecodeLimit::Nesting { observed, maximum } => {
            DecodeError::limit(DecodeLimit::Nesting { observed, maximum })
        },
        proto::numbers_table_physical_sort_codec::DecodeLimit::Records { observed, maximum }
        | proto::numbers_table_physical_sort_codec::DecodeLimit::Elements { observed, maximum } => {
            DecodeError::limit(DecodeLimit::States { observed, maximum })
        },
        proto::numbers_table_physical_sort_codec::DecodeLimit::OutputBytes {
            observed,
            maximum,
        } => DecodeError::limit(DecodeLimit::OutputBytes { observed, maximum }),
        proto::numbers_table_physical_sort_codec::DecodeLimit::ScratchBytes {
            observed,
            maximum,
        } => DecodeError::limit(DecodeLimit::ScratchBytes { observed, maximum }),
        proto::numbers_table_physical_sort_codec::DecodeLimit::Allocation { requested } => {
            DecodeError::allocation(requested)
        },
        // A cross-crate match on the non-exhaustive physical sort limit needs a fallback.
        _ => DecodeError::invalid("column/row UID-map strict codec rejected payload"),
    }
}
