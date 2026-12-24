//! Check field routing and encoding restrictions for Keynote records.

use super::projections::check_codec;

#[test]
fn show_routing_and_encoding() {
    check_codec(
        "keynote/show",
        &[
            "const SHOW_UI_STATE_FIELD: u32 = 1;",
            "const SHOW_THEME_FIELD: u32 = 2;",
            "const SHOW_SLIDE_TREE_FIELD: u32 = 3;",
            "const SHOW_SIZE_FIELD: u32 = 4;",
            "const SHOW_STYLESHEET_FIELD: u32 = 5;",
            "const SHOW_SLIDE_NUMBERS_VISIBLE_FIELD: u32 = 6;",
            "const SHOW_RECORDING_FIELD: u32 = 7;",
            "const SHOW_LOOP_PRESENTATION_FIELD: u32 = 8;",
            "const SHOW_MODE_FIELD: u32 = 9;",
            "const SHOW_AUTOPLAY_TRANSITION_DELAY_FIELD: u32 = 10;",
            "const SHOW_AUTOPLAY_BUILD_DELAY_FIELD: u32 = 11;",
            "const SHOW_IDLE_TIMER_ACTIVE_FIELD: u32 = 15;",
            "const SHOW_IDLE_TIMER_DELAY_FIELD: u32 = 16;",
            "const SHOW_SOUNDTRACK_FIELD: u32 = 17;",
            "const SHOW_AUTOMATICALLY_PLAYS_UPON_OPEN_FIELD: u32 = 18;",
            "const SHOW_SLIDE_LIST_FIELD: u32 = 19;",
            "const SLIDE_TREE_ROOT_FIELD: u32 = 1;",
            "const SLIDE_TREE_SLIDES_FIELD: u32 = 2;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;",
            "const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;",
            "const SIZE_WIDTH_FIELD: u32 = 1;",
            "const SIZE_HEIGHT_FIELD: u32 = 2;",
        ],
        &["try_encode", ".encode("],
    );
}

#[test]
fn theme_routing_and_encoding() {
    assert!(include_str!("../../src/keynote/mod.rs").contains("pub mod theme;"));
    check_codec(
        "keynote/theme",
        &[
            "const THEME_SUPER_FIELD: u32 = 1;",
            "const THEME_TEMPLATES_FIELD: u32 = 2;",
            "const THEME_UUID_FIELD: u32 = 3;",
            "const THEME_DEFAULT_TEMPLATE_FIELD: u32 = 5;",
            "const THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD: u32 = 6;",
            "const THEME_DEFAULT_TEMPLATE_GUESS_FIELD: u32 = 7;",
            "const THEME_LIVE_VIDEO_FIELD: u32 = 9;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;",
            "const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
        ],
        &["prost::", "try_encode", "RepeatedView", "LazyRepeatedView"],
    );
}

#[test]
fn soundtrack_settings_routing_and_encoding() {
    check_codec(
        "keynote/soundtrack_settings",
        &["projection::SoundtrackArchiveLazyView"],
        &["RepeatedView", "LazyRepeatedView", "try_encode", ".encode("],
    );
}
#[test]
fn slide_background_routing_and_encoding() {
    check_codec(
        "keynote/slide_background",
        &[
            "const FILL_COLOR_FIELD: u32 = 1;",
            "const FILL_GRADIENT_FIELD: u32 = 2;",
            "const FILL_IMAGE_FIELD: u32 = 3;",
            "const COLOR_MODEL_FIELD: u32 = 1;",
            "const COLOR_RED_FIELD: u32 = 3;",
            "const COLOR_GREEN_FIELD: u32 = 4;",
            "const COLOR_BLUE_FIELD: u32 = 5;",
            "const COLOR_ALPHA_FIELD: u32 = 6;",
            "const COLOR_SPACE_FIELD: u32 = 12;",
            "const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;",
        ],
        &["prost::", "try_encode", ".encode("],
    );
}

#[test]
fn slide_transition_routing_and_encoding() {
    check_codec(
        "keynote/slide_transition",
        &[
            "const SLIDE_TRANSITION_FIELD: u32 = 4;",
            "const TRANSITION_ATTRIBUTES_FIELD: u32 = 2;",
            "const ATTRIBUTES_ANIMATION_FIELD: u32 = 8;",
        ],
        &["try_encode", ".encode("],
    );
}

#[test]
fn slide_number_routing_and_encoding() {
    check_codec(
        "keynote/slide_number",
        &[],
        &["RepeatedView", "LazyRepeatedView", "try_encode", ".encode("],
    );
}

#[test]
fn read_only_projections() {
    for codec in [
        "keynote/document",
        "keynote/slide_drawables",
        "keynote/placeholder_text",
        "keynote/speaker_notes",
    ] {
        check_codec(codec, &[], &["try_encode", ".encode("]);
    }
}

#[test]
fn movie_caption_routing_and_encoding() {
    check_codec(
        "keynote/movie_caption",
        &[
            "const MOVIE_DRAWABLE_SUPER_FIELD: u32 = 1;",
            "const DRAWABLE_TITLE_FIELD: u32 = 10;",
            "const DRAWABLE_CAPTION_FIELD: u32 = 11;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "pub fn decode_movie_caption(",
            "fn preflight_movie_caption(",
            "fn next_strict_field<",
        ],
        &["prost", "try_encode", ".encode("],
    );
}

#[test]
fn movie_geometry_routing_and_encoding() {
    check_codec(
        "keynote/movie_geometry",
        &[
            "const MOVIE_SUPER_FIELD: u32 = 1;",
            "const DRAWABLE_GEOMETRY_FIELD: u32 = 1;",
            "const GEOMETRY_POSITION_FIELD: u32 = 1;",
            "const GEOMETRY_SIZE_FIELD: u32 = 2;",
            "pub fn decode_movie_geometry(",
            "pub fn prepare_movie_geometry_rewrite",
            "pub fn rewrite_movie_geometry(",
            "pub fn decode_movie_position(",
            "pub fn prepare_movie_position_rewrite",
            "pub fn rewrite_movie_position(",
            "fn parse_field(",
        ],
        &["prost", "try_encode", ".encode("],
    );
}

#[test]
fn media_routing_and_encoding() {
    check_codec(
        "keynote/media",
        &["litchi_iwa_protos::buffa_data_reference_generated::LitchiIwaDataReferenceProjection::"],
        &[],
    );
}

#[test]
fn media_properties_routing_and_encoding() {
    check_codec(
        "keynote/media_properties",
        &[
            "pub fn decode_movie_properties<'source>(",
            "pub fn prepare_movie_properties_rewrite",
            "pub fn rewrite_movie_properties(",
        ],
        &["prost", "try_encode", ".encode("],
    );
}

#[test]
fn media_creation_routing_and_encoding() {
    check_codec(
        "keynote/media_creation",
        &[
            "pub struct MediaArchiveWrite",
            "pub enum MediaKind",
            "pub fn encode_media_archive(",
            "pub fn encode_media_archive_with_report(",
            "litchi_iwa_protos::buffa_keynote_media_creation_generated::",
            "ViewEncode as _",
            "try_encoded_len",
            "try_encode_bounded",
            "fn validate_write(",
            "const MAX_DEFAULT_OUTPUT_BYTES: usize",
            "canonical_standin_payload",
        ],
        &[],
    );
}

#[test]
fn build_creation_routing_and_encoding() {
    check_codec(
        "keynote/build_creation",
        &[
            "pub fn encode_start_audio_build(",
            "pub fn encode_start_audio_chunk(",
            "pub fn encode_start_movie_build(",
            "pub fn encode_start_movie_chunk(",
            "use buffa::ViewEncode;",
            "try_encoded_len",
            "try_encode_bounded",
            "litchi_iwa_protos::buffa_keynote_build_creation_generated::",
            "fn validate_write(",
            "pub struct StartAudioBuildWrite",
            "pub struct StartMovieBuildWrite",
            "pub enum EncodeLimit",
        ],
        &[],
    );
}
