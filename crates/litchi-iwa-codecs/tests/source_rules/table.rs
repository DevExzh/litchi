//! Check table codec routes against their schema projections.

use super::projections::check_codec;

#[test]
fn group_node_category_routing_and_encoding() {
    check_codec(
        "table/group_node_category",
        &[
            "const GROUP_UID_FIELD: u32 = 1;",
            "const GROUP_CHILD_FIELD: u32 = 3;",
            "const GROUP_CELL_VALUE_FIELD: u32 = 7;",
            "const BOOLEAN_VALUE_FIELD: u32 = 2;",
            "const DATE_VALUE_FIELD: u32 = 3;",
            "const NUMBER_VALUE_FIELD: u32 = 4;",
            "const STRING_VALUE_FIELD: u32 = 5;",
        ],
        &[],
    );
}

#[test]
fn info_routing_and_encoding() {
    check_codec(
        "table/info",
        &[],
        &[
            "to_owned_message",
            "encode_to_vec",
            "try_encode",
            ".encode(",
        ],
    );
}

#[test]
fn model_discovery_routing_and_encoding() {
    check_codec(
        "table/model_discovery",
        &[
            "const TABLE_NAME_FIELD: u32 = 8;",
            "pub const fn table_name(self)",
            "pub fn decode_table_model(",
            "pub fn decode_table_model_with_report(",
            "names_projection::NumbersTableModelArchiveLazyView<'_>",
            "names.table_name",
            "pub struct TableModelNameWrite<'name>",
            "pub struct TableModelNameRewriteReport",
            "pub struct TableModelNameRewriteRequirements",
            "pub struct TableModelNameRewriteLimits",
            "pub struct TableModelNameRewriteOutput",
            "pub struct PreparedTableModelNameRewrite<'source, 'name>",
            "pub fn prepare_table_model_name_rewrite<'source, 'name>(",
            "pub fn rewrite_table_model_name(",
            "pub fn rewrite_table_model_name_with_report(",
            "pub fn table_model_source_fingerprint(",
            "litchi_iwa_protos::buffa_numbers_names_generated::LitchiIwaProjection as names_projection;",
        ],
        &[],
    );
}

#[test]
fn title_routing_and_encoding() {
    let modules = super::fs::read_to_string("src/table/mod.rs").unwrap();
    assert_eq!(modules.matches("#[doc(hidden)]\npub mod title;").count(), 1);
    check_codec(
        "table/title",
        &[
            "const TABLE_NAME_ENABLED_FIELD: u32 = 22;",
            "const TABLE_NAME_STYLE_FIELD: u32 = 30;",
            "const TABLE_NAME_HEIGHT_FIELD: u32 = 33;",
            "const TABLE_NAME_SHAPE_STYLE_FIELD: u32 = 36;",
            "const TABLE_NAME_BORDER_ENABLED_FIELD: u32 = 37;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;",
            "const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;",
            "const MAX_RECURSION: u32 = 64;",
            "const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;",
            "const MIN_SIGN_EXTENDED_I32: u64 = 0xffff_ffff_8000_0000;",
            "pub fn decode_table_title_settings(",
            "pub fn decode_table_title_settings_with_report(",
            "reference_projection::NumbersSheetReferenceArchiveLazyView<'_>",
        ],
        &[
            "buffa_numbers_sheet_order_generated::LitchiIwaProjection as projection",
            "RepeatedView",
            "LazyRepeatedView",
            "prost::",
            "to_owned_message",
            "encode_to_vec",
            "try_encode",
            ".encode(",
        ],
    );
}

#[test]
fn header_settings_routing_and_encoding() {
    check_codec(
        "table/header_settings",
        &[
            "const TABLE_ROWS_FIELD: u32 = 6;",
            "const TABLE_COLUMNS_FIELD: u32 = 7;",
            "const HEADER_ROWS_FIELD: u32 = 9;",
            "const HEADER_COLUMNS_FIELD: u32 = 10;",
            "const FOOTER_ROWS_FIELD: u32 = 11;",
            "const HEADER_ROWS_FROZEN_FIELD: u32 = 12;",
            "const HEADER_COLUMNS_FROZEN_FIELD: u32 = 13;",
            "const REPEATING_HEADER_ROWS_FIELD: u32 = 29;",
            "const REPEATING_HEADER_COLUMNS_FIELD: u32 = 32;",
            "const MAX_RECURSION: u32 = 64;",
        ],
        &[
            "to_owned_message",
            "encode_to_vec",
            "try_encode",
            ".encode(",
        ],
    );
}

#[test]
fn sort_order_routing_and_encoding() {
    check_codec(
        "table/sort_order",
        &[
            "pub struct SortOrderSnapshot",
            "pub struct SortRule",
            "pub fn decode_table_sort_order(",
            "pub fn decode_table_sort_order_with_report(",
            "pub fn prepare_table_sort_order_rewrite",
            "pub struct PreparedTableSortOrderRewrite",
            "pub struct RewriteExecutionRequirements",
            "pub struct RewriteExecutionLimits",
            "pub fn rewrite_table_sort_order(",
            "const SORT_ORDER_FIELD: u32 = 44;",
            "const SORT_RULES_FIELD: u32 = 2;",
            "unknown overlong",
        ],
        &[],
    );
    check_sort_sources(
        "sort_order",
        &["prost::", "encode_to_vec", "to_owned_message"],
    );
}

#[test]
fn physical_sort_routing_and_encoding() {
    check_codec(
        "table/physical_sort",
        &[
            "pub struct DecodeOptions",
            "pub fn plan_tile_rows_rewrite<",
            "pub fn plan_header_storage_bucket_rows<",
            "pub fn plan_column_row_uid_map_rewrite<",
            "pub fn decode_column_row_uid_map(",
            "fn parity_tile(",
            "fn parity_uid_map(",
        ],
        &[],
    );
    check_sort_sources(
        "physical_sort",
        &["prost::", "encode_to_vec", "to_owned_message", "try_encode"],
    );
}

// The sort codecs also forbid these operations in their test oracles.
fn check_sort_sources(codec: &str, forbidden: &[&str]) {
    let file = format!("src/table/{codec}.rs");
    let directory = format!("src/table/{codec}/");
    for row in super::ROLES.lines() {
        let path = row.split_ascii_whitespace().next().unwrap();
        if path == file || path.starts_with(&directory) {
            let source = super::fs::read_to_string(path).unwrap();
            for marker in forbidden {
                assert!(!source.contains(marker), "{path}: {marker}");
            }
        }
    }
}

#[test]
fn formula_routing_and_encoding() {
    let modules = super::fs::read_to_string("src/table/mod.rs").unwrap();
    assert_eq!(
        modules.matches("#[doc(hidden)]\npub mod formula;").count(),
        1
    );
    let source = check_codec(
        "table/formula",
        &[],
        &[
            "prost::",
            "to_owned_message",
            "encode_to_vec",
            "try_encode",
            "RepeatedView",
            "LazyRepeatedView",
        ],
    );
    for marker in [
        "pub struct DecodeOptions",
        "pub struct FormulaContext",
        "pub enum FormulaNode",
        "pub struct LocalPrecedent",
        "pub struct UnsupportedLocal",
        "pub trait FormulaVisitor",
        "pub trait FormulaDependencyVisitor",
        "pub struct DecodeReport",
        "pub fn inspect_formula_archive",
        "pub fn inspect_formula_dependencies_with_visitor",
        "pub fn decode_formula_archive_with_visitor",
        "pub enum FormulaRenderEvent",
        "pub trait FormulaRenderVisitor",
        "pub fn decode_formula_archive_for_render",
        "pub enum FormulaWriteNode",
        "pub struct FormulaWritePlan",
        "pub struct FormulaWriteRequirements",
        "pub fn plan_formula_archive",
        "pub fn execute_formula_archive_plan",
        "preflight_callback_pass",
    ] {
        assert!(source.contains(marker), "{marker}");
    }
}
