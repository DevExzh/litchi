//! Check routing and encoding restrictions for Pages records.

use super::projections::check_codec;

#[test]
fn section_routing_and_encoding() {
    check_codec(
        "pages/section",
        &[
            "const INHERIT_HEADER_FOOTER_FIELD: u32 = 17;",
            "const FIRST_PAGE_DIFFERENT_FIELD: u32 = 18;",
            "const EVEN_ODD_PAGES_DIFFERENT_FIELD: u32 = 19;",
            "const SECTION_START_FIELD: u32 = 20;",
            "const PAGE_NUMBERING_FIELD: u32 = 21;",
            "const STARTING_PAGE_NUMBER_FIELD: u32 = 22;",
            "const FIRST_TEMPLATE_FIELD: u32 = 23;",
            "const EVEN_TEMPLATE_FIELD: u32 = 24;",
            "const ODD_TEMPLATE_FIELD: u32 = 25;",
            "const SECTION_NAME_FIELD: u32 = 26;",
            "const FIRST_PAGE_HIDES_HEADER_FOOTER_FIELD: u32 = 28;",
            "const GUIDE_STORAGE_FIELD: u32 = 29;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;",
            "const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;",
            "const MAX_RECURSION: u32 = 64;",
            "const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;",
        ],
        &["prost", "try_encode", ".encode("],
    );
}

#[test]
fn section_background_routing_and_encoding() {
    check_codec(
        "pages/section_background",
        &[
            "const SECTION_BACKGROUND_FIELD: u32 = 30;",
            "const FILL_COLOR_FIELD: u32 = 1;",
            "const COLOR_MODEL_FIELD: u32 = 1;",
            "const COLOR_SPACE_FIELD: u32 = 12;",
        ],
        &["try_encode", ".encode("],
    );
}

#[test]
fn drawable_order_routing_and_encoding() {
    check_codec(
        "pages/drawable_order",
        &[
            "const DRAWABLES_FIELD: u32 = 1;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;",
            "const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;",
            "pub struct DrawableOrderSnapshot<'source>",
            "pub struct DrawableOrderWrite<'identifiers>",
            "pub fn decode_drawable_order(",
            "pub fn decode_drawable_order_with_report(",
            "pub fn rewrite_drawable_order(",
            "pub fn rewrite_drawable_order_with_report(",
            "fn scan_order(",
            "fn emit_order(",
        ],
        &["prost", "try_encode", "Vec<ReferenceSnapshot", "Vec<u64>"],
    );
}
