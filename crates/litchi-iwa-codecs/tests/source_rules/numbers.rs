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
