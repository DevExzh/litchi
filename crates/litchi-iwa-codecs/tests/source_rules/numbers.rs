//! Check Numbers codec routes against their schema projections.

use super::projections::check_codec;

#[test]
fn names_routing_and_encoding() {
    check_codec(
        "numbers/names",
        &[
            "const SHEET_NAME_FIELD: u32 = 1;",
            "const FORM_SHEET_SUPER_FIELD: u32 = 1;",
            "const TABLE_MODEL_ID_FIELD: u32 = 1;",
            "const TABLE_MODEL_NAME_FIELD: u32 = 8;",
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
fn sheet_order_routing_and_encoding() {
    check_codec(
        "numbers/sheet_order",
        &[
            "const DOCUMENT_SHEETS_FIELD: u32 = 1;",
            "const DOCUMENT_SIDEBAR_ORDER_FIELD: u32 = 5;",
            "const TREE_NODE_CHILDREN_FIELD: u32 = 2;",
            "const TREE_NODE_OBJECT_FIELD: u32 = 3;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;",
            "const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;",
            "const MAX_RECURSION: u32 = 64;",
            "pub fn decode_document_sheet_order(",
            "pub fn decode_document_sheet_order_with_report(",
            "pub fn decode_tree_node(",
            "pub fn decode_tree_node_with_report(",
        ],
        &[
            "prost",
            "to_owned_message",
            "encode_to_vec",
            "try_encode",
            ".encode(",
        ],
    );
}

#[test]
fn custom_format_routing_and_encoding() {
    let modules = super::fs::read_to_string("src/numbers/mod.rs").unwrap();
    assert_eq!(
        modules
            .matches("#[doc(hidden)]\npub mod custom_format;")
            .count(),
        1
    );
    check_codec(
        "numbers/custom_format",
        &[
            "pub const CUSTOM_FORMAT_REGISTRY_MESSAGE_TYPE: u32 = 222;",
            "pub const CUSTOM_FORMAT_LIST_MESSAGE_TYPE: u32 = CUSTOM_FORMAT_REGISTRY_MESSAGE_TYPE;",
            "pub const CUSTOM_FORMAT_REGISTRY_REFERENCE_FIELD: u32 = 9;",
            "pub const CUSTOM_FORMAT_LIST_KIND: u32 = 6;",
            "pub const NATIVE_CUSTOM_NUMBER_FORMAT_TYPE: u32 = 270;",
            "pub const NATIVE_CUSTOM_TEXT_FORMAT_TYPE: u32 = 271;",
            "pub const NATIVE_CUSTOM_DATE_TIME_FORMAT_TYPE: u32 = 272;",
            "pub const NATIVE_CUSTOM_FRACTION_SENTINEL: u32 = u32::MAX - 2;",
            "pub struct FormatStructSnapshot<'source>",
            "pub struct FormatStructWrite<'source>",
            "pub struct CustomFormatSnapshot<'source>",
            "pub struct CustomFormatWrite<'source, 'conditions>",
            "pub struct CustomFormatListSnapshot<'source>",
            "pub struct CustomFormatListWrite<'source, 'items>",
            "pub struct PreparedCustomFormatRewrite<'source, 'conditions>",
            "pub struct PreparedCustomFormatListRewrite<'source, 'items>",
            "pub fn decode_format_struct(",
            "pub fn decode_custom_format(",
            "pub fn decode_custom_format_list(",
            "pub fn prepare_custom_format_rewrite<'source, 'conditions>(",
            "pub fn rewrite_custom_format(",
            "pub fn prepare_custom_format_write<'source, 'conditions>(",
            "pub fn canonical_custom_format(",
            "pub fn prepare_custom_format_list_rewrite<'source, 'items>(",
            "pub fn rewrite_custom_format_list(",
            "pub fn prepare_custom_format_list_write<'source, 'items>(",
            "pub fn canonical_custom_format_list(",
            "fn decode_uuid_with_budget(",
            "fn validate_unique_uuids(",
            "buffa_numbers_table_cell_custom_format_generated::",
        ],
        &[
            "prost::",
            "to_owned_message",
            "encode_to_vec",
            "try_encode",
            ".encode(",
        ],
    );
}
