//! Check the table hidden-state codec's preflight and lazy view routes.

use super::{
    lexed_source::{rust_code_marker_count, rust_function_body_contains_marker},
    projections::check_codec,
};

#[test]
fn hidden_state_routing_and_preflight() {
    const ROUTER_DECLARATIONS: [&str; 39] = [
        "const TABLE_INFO_SUPER_FIELD: u32 = 1;",
        "const TABLE_INFO_MODEL_FIELD: u32 = 2;",
        "const TABLE_INFO_VIEW_UIDS_FIELD: u32 = 6;",
        "const TABLE_INFO_HIDDEN_STATES_UUID_FIELD: u32 = 8;",
        "const TABLE_MODEL_ROWS_FIELD: u32 = 6;",
        "const TABLE_MODEL_COLUMNS_FIELD: u32 = 7;",
        "const TABLE_MODEL_HIDDEN_ROWS_FIELD: u32 = 14;",
        "const TABLE_MODEL_HIDDEN_COLUMNS_FIELD: u32 = 15;",
        "const TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD: u32 = 34;",
        "const TABLE_MODEL_ROW_FORMULA_OWNER_FIELD: u32 = 35;",
        "const TABLE_MODEL_USER_HIDDEN_ROWS_FIELD: u32 = 41;",
        "const TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD: u32 = 42;",
        "const TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD: u32 = 70;",
        "const UUID_LOWER_FIELD: u32 = 1;",
        "const UUID_UPPER_FIELD: u32 = 2;",
        "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
        "const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;",
        "const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;",
        "const OWNER_UID_FIELD: u32 = 1;",
        "const OWNER_STATES_FIELD: u32 = 2;",
        "const STATE_UID_FIELD: u32 = 1;",
        "const STATE_COLUMN_EXTENT_FIELD: u32 = 2;",
        "const STATE_ROW_EXTENT_FIELD: u32 = 3;",
        "const EXTENT_UID_FIELD: u32 = 1;",
        "const EXTENT_BASE_STATES_FIELD: u32 = 2;",
        "const EXTENT_DIRECTION_FIELD: u32 = 3;",
        "const EXTENT_NEEDS_FILTER_UPDATE_FIELD: u32 = 6;",
        "const EXTENT_FILTER_SET_FIELD: u32 = 8;",
        "const ROW_STATE_UID_FIELD: u32 = 1;",
        "const ROW_STATE_USER_HIDDEN_FIELD: u32 = 2;",
        "const ROW_STATE_FILTERED_FIELD: u32 = 3;",
        "const ROW_STATE_PIVOT_HIDDEN_FIELD: u32 = 4;",
        "const MAX_RECURSION: u32 = 64;",
        "pub fn decode_table_info(",
        "pub fn decode_table_model(",
        "pub fn decode_hidden_states_owner(",
        "pub fn decode_hidden_state_extent(",
        "pub fn decode_row_or_column_state(",
        "pub fn rewrite_table_info(",
    ];
    const REWRITE_DECLARATIONS: [&str; 9] = [
        "pub fn rewrite_table_model(",
        "pub fn rewrite_hidden_states_owner(",
        "pub fn rewrite_hidden_state_extent(",
        "pub fn rewrite_row_or_column_state(",
        "pub fn prepare_table_info_rewrite<'source>(",
        "pub fn prepare_table_model_rewrite<'source>(",
        "pub fn prepare_hidden_states_owner_rewrite<'source>(",
        "pub fn prepare_hidden_state_extent_rewrite<'source>(",
        "pub fn prepare_row_or_column_state_rewrite<'source>(",
    ];
    const PREFLIGHT_DECLARATIONS: &[&str] = &[
        "fn scan_fields(",
        "fn parse_uuid<'source>(",
        "fn parse_reference(",
        "fn parse_table_info<'source>(",
        "fn parse_table_model<'source>(",
        "fn parse_owner<'source>(",
        "fn parse_hidden_states<'source>(",
        "fn parse_extent<'source>(",
        "fn parse_row_state<'source>(",
        "fn cross_check_uuid(",
        "fn cross_check_reference(",
        "fn cross_check_table_info(",
        "fn cross_check_table_model(",
        "fn cross_check_owner(",
        "fn cross_check_extent(",
        "fn cross_check_row_state(",
        "fn parse_formula_owner_dependencies(",
        "fn cross_check_formula_owner_dependencies(",
        "fn parse_hidden_state_formula_owner(",
        "fn cross_check_hidden_state_formula_owner(",
        "fn parse_filter_set(",
        "fn cross_check_filter_set(",
        "fn parse_cfuuid(",
        "fn cross_check_cfuuid(",
    ];
    const LAZY_VIEW_DECLARATIONS: &[&str] = &[
        "projection::UuidLazyView<'_>",
        "projection::ReferenceLazyView<'_>",
        "projection::TableInfoArchiveLazyView<'_>",
        "projection::TableModelArchiveLazyView<'_>",
        "projection::HiddenStatesOwnerArchiveLazyView<'_>",
        "projection::HiddenStateExtentArchiveLazyView<'_>",
        "projection::RowOrColumnStateLazyView<'_>",
    ];
    const DEPENDENCY_ROUTER_DECLARATIONS: &[&str] = &[
        "const TABLE_MODEL_FILTERED_ROWS_FIELD: u32 = 40;",
        "const TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD: u32 = 46;",
        "const FORMULA_OWNER_UID_FIELD: u32 = 1;",
        "const FORMULA_OWNER_INTERNAL_ID_FIELD: u32 = 2;",
        "const FORMULA_OWNER_KIND_FIELD: u32 = 3;",
        "const FORMULA_OWNER_REFERENCE_FIELD: u32 = 11;",
        "const FORMULA_OWNER_BASE_UID_FIELD: u32 = 12;",
        "const HIDDEN_FORMULA_OWNER_ID_FIELD: u32 = 1;",
        "const HIDDEN_FORMULA_OWNER_NEEDS_UPDATE_FIELD: u32 = 3;",
        "const FILTER_SET_TYPE_FIELD: u32 = 1;",
        "const FILTER_SET_ENABLED_FIELD: u32 = 2;",
        "const FILTER_SET_NEEDS_FORMULA_REWRITE_FIELD: u32 = 4;",
        "const FILTER_SET_OFFSETS_FIELD: u32 = 5;",
        "pub const COLUMN_ROW_UID_MAP_MESSAGE_TYPE: u32 = 6_267;",
        "pub const LEGACY_COLUMN_ROW_UID_MAP_MESSAGE_TYPE: u32 = 6_200;",
        "pub const FORMULA_OWNER_DEPENDENCIES_MESSAGE_TYPE: u32 = 4_008;",
        "pub const HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE: u32 = 6_204;",
        "pub const FILTER_SET_MESSAGE_TYPE: u32 = 6_220;",
        "pub fn validate_column_row_uid_map_message_type(",
        "pub fn qualify_column_row_uid_map(",
        "pub fn decode_formula_owner_dependencies(",
        "pub fn decode_formula_owner_dependencies_with_report(",
        "pub fn decode_hidden_state_formula_owner(",
        "pub fn decode_hidden_state_formula_owner_with_report(",
        "pub fn decode_filter_set(",
        "pub fn decode_filter_set_with_report(",
    ];
    const DEPENDENCY_LAZY_VIEW_DECLARATIONS: &[&str] = &[
        "projection::FormulaOwnerDependenciesArchiveLazyView<'_>",
        "projection::HiddenStateFormulaOwnerArchiveLazyView<'_>",
        "projection::FilterSetArchiveLazyView<'_>",
        "projection::CFUUIDArchiveLazyView<'_>",
    ];
    // Keep each public report-producing wrapper tied to its own strict
    // preflight/cross-check pair.  These checks are deliberately set-based:
    // implementation order is free to evolve, while a wrapper cannot become a
    // raw generated-view shortcut without a test failure.
    const STRICT_WRAPPER_CALLS: [(&str, &str); 8] = [
        (
            "pub fn decode_table_info_with_report(",
            "cross_check_table_info(source, &parsed, options)?;",
        ),
        (
            "pub fn decode_table_model_with_report(",
            "cross_check_table_model(source, &parsed, options)?;",
        ),
        (
            "pub fn decode_hidden_states_owner_with_report(",
            "cross_check_owner(source, &parsed, options)?;",
        ),
        (
            "pub fn decode_hidden_state_extent_with_report(",
            "cross_check_extent(source, &parsed, options)?;",
        ),
        (
            "pub fn decode_row_or_column_state_with_report(",
            "cross_check_row_state(source, &parsed, options)?;",
        ),
        (
            "pub fn decode_formula_owner_dependencies_with_report(",
            "cross_check_formula_owner_dependencies(source, &parsed, options)?;",
        ),
        (
            "pub fn decode_hidden_state_formula_owner_with_report(",
            "cross_check_hidden_state_formula_owner(source, &parsed, options)?;",
        ),
        (
            "pub fn decode_filter_set_with_report(",
            "cross_check_filter_set(source, &parsed, options)?;",
        ),
    ];
    const PRODUCTION_CORE_MARKERS: &[&str] = &[
        "pub struct DecodeOptions",
        "pub struct DecodeReport",
        "pub struct RewriteExecutionLimits",
        "pub struct RewriteExecutionRequirements",
        "pub struct PreparedRewrite<'source>",
        "fn validate_input(source: &[u8], options: DecodeOptions)",
        "fn check_execution_limits(",
        "fn measure_rewrite(",
        "fn emit_rewrite(",
    ];

    let codec = check_codec("table/hidden_state", &[], &[]);
    for marker in ["RepeatedView", "OwnedView", "decode_view("] {
        assert_eq!(rust_code_marker_count(&codec, marker), 0, "{marker}");
    }
    for marker in ROUTER_DECLARATIONS
        .iter()
        .chain(DEPENDENCY_ROUTER_DECLARATIONS)
        .chain(&REWRITE_DECLARATIONS)
        .chain(PREFLIGHT_DECLARATIONS)
        .chain(PRODUCTION_CORE_MARKERS)
    {
        assert_eq!(rust_code_marker_count(&codec, marker), 1, "{marker}");
    }
    for (wrapper, call) in STRICT_WRAPPER_CALLS {
        assert_eq!(rust_code_marker_count(&codec, wrapper), 1, "{wrapper}");
        for marker in ["validate_input(source, options)?;", call] {
            assert!(
                rust_function_body_contains_marker(&codec, wrapper, marker),
                "{wrapper}: {marker}"
            );
        }
    }
    // The table model and standalone owner share the owner envelope.
    for marker in LAZY_VIEW_DECLARATIONS
        .iter()
        .chain(DEPENDENCY_LAZY_VIEW_DECLARATIONS)
    {
        assert!(rust_code_marker_count(&codec, marker) >= 1, "{marker}");
    }
    assert!(
        rust_code_marker_count(&codec, "options.buffa().decode_lazy_view(")
            >= LAZY_VIEW_DECLARATIONS.len() + DEPENDENCY_LAZY_VIEW_DECLARATIONS.len()
    );
}
