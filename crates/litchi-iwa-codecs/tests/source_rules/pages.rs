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

#[test]
fn body_routing_and_encoding() {
    check_codec(
        "pages/body",
        &[
            "const DOCUMENT_BODY_STORAGE_FIELD: u32 = 4;",
            "const DOCUMENT_INITIAL_SECTION_FIELD: u32 = 5;",
            "const DOCUMENT_SUPER_FIELD: u32 = 15;",
            "const BOUNDARY_CHARACTER_INDEX_FIELD: u32 = 1;",
            "const BOUNDARY_SECTION_FIELD: u32 = 2;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;",
            "const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
        ],
        &["try_encode", ".encode("],
    );
}

#[test]
fn page_layout_routing_and_encoding() {
    check_codec(
        "pages/page_layout",
        &[
            "const SUPER: u32 = 15;",
            "const BODY_STORAGE: u32 = 4;",
            "const INITIAL_SECTION: u32 = 5;",
            "const WIDTH: u32 = 30;",
            "const HEIGHT: u32 = 31;",
            "const LEFT: u32 = 32;",
            "const RIGHT: u32 = 33;",
            "const TOP: u32 = 34;",
            "const BOTTOM: u32 = 35;",
            "const HEADER: u32 = 36;",
            "const FOOTER: u32 = 37;",
            "const SCALE: u32 = 38;",
            "const VERTICAL: u32 = 39;",
            "const ORIENTATION: u32 = 42;",
            "const MAX_RECURSION: u32 = 64;",
        ],
        &["try_encode", ".encode("],
    );
}

#[test]
fn document_settings_routing_and_encoding() {
    check_codec(
        "pages/document_settings",
        &[
            "const ROOT_SUPER: u32 = 15;",
            "const ROOT_SETTINGS: u32 = 7;",
            "const ROOT_BODY_STORAGE: u32 = 4;",
            "const ROOT_INITIAL_SECTION: u32 = 5;",
            "const REFERENCE_IDENTIFIER: u32 = 1;",
            "const REFERENCE_TYPE: u32 = 2;",
            "const REFERENCE_EXTERNAL: u32 = 3;",
            "const SETTINGS_BODY: u32 = 1;",
            "const SETTINGS_HEADERS: u32 = 2;",
            "const SETTINGS_FOOTERS: u32 = 3;",
            "const SETTINGS_HYPHENATION: u32 = 9;",
            "const SETTINGS_USE_LIGATURES: u32 = 10;",
            "const SETTINGS_FOOTNOTE_KIND: u32 = 30;",
            "const SETTINGS_FOOTNOTE_FORMAT: u32 = 31;",
            "const SETTINGS_FOOTNOTE_NUMBERING: u32 = 32;",
            "const SETTINGS_FOOTNOTE_GAP: u32 = 33;",
            "const SETTINGS_FACING_PAGES: u32 = 34;",
            "const MAX_RECURSION: u32 = 64;",
        ],
        &["try_encode", ".encode("],
    );
}

#[test]
fn footnote_routing_and_encoding() {
    check_codec(
        "pages/footnote",
        &[
            "const FOOTNOTE_SUPER_FIELD: u32 = 1;",
            "const FOOTNOTE_CONTAINED_STORAGE_FIELD: u32 = 2;",
            "const FOOTNOTE_CUSTOM_MARK_FIELD: u32 = 3;",
            "const TEXTUAL_STRING_EQUIVALENT_FIELD: u32 = 1;",
            "const TEXTUAL_KIND_FIELD: u32 = 2;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;",
            "const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
            "pub fn decode_footnote_reference",
            "decode_lazy_view",
        ],
        &["try_encode", ".encode("],
    );
}

#[test]
fn footnote_marker_routing_and_encoding() {
    check_codec(
        "pages/footnote_marker",
        &[
            "const TEXTUAL_STRING_EQUIVALENT_FIELD: u32 = 1;",
            "const TEXTUAL_KIND_FIELD: u32 = 2;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
            "pub fn decode_textual_attachment",
            "decode_lazy_view",
            "pub const fn raw(self)",
        ],
        &["try_encode", ".encode("],
    );
}

#[test]
fn media_routing_and_encoding() {
    check_codec(
        "pages/media",
        &[
            "const AUDIO_ONLY_FIELD: u32 = 9;",
            "const IS_LIVE_VIDEO_FIELD: u32 = 30;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
            "pub struct MovieAudioFlagSnapshot",
            "pub type MovieMediaFlagSnapshot = MovieAudioFlagSnapshot;",
            "pub fn decode_movie_media_flags(",
            "pub fn decode_movie_audio_only(",
            "decode_lazy_view",
            "litchi_iwa_protos::buffa_pages_media_generated::",
            "Unknown source fields are never materialized or",
        ],
        &[],
    );
}

#[test]
fn movie_caption_routing_and_encoding() {
    check_codec(
        "drawable/movie_caption",
        &[
            "const CAPTION_INFO_SUPER_FIELD: u32 = 1;",
            "const CAPTION_INFO_PLACEMENT_FIELD: u32 = 2;",
            "const CAPTION_INFO_KIND_FIELD: u32 = 3;",
            "const SHAPE_INFO_SUPER_FIELD: u32 = 1;",
            "const SHAPE_INFO_DEPRECATED_STORAGE_FIELD: u32 = 2;",
            "const SHAPE_INFO_OWNED_STORAGE_FIELD: u32 = 4;",
            "const SHAPE_INFO_IS_TEXT_BOX_FIELD: u32 = 6;",
            "const SHAPE_SUPER_FIELD: u32 = 1;",
            "const SHAPE_STYLE_FIELD: u32 = 2;",
            "const DRAWABLE_PARENT_FIELD: u32 = 2;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
            "pub fn decode_caption_info(",
        ],
        &["try_encode", ".encode("],
    );
}
