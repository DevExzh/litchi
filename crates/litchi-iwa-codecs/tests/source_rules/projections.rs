//! Keep field routing and encoding restrictions beside the handwritten codecs.

use super::{Path, ROLES, fs, production_codec_source};

fn production(codec: &str) -> String {
    let file = format!("src/{codec}.rs");
    let directory = format!("src/{codec}/");
    let root = fs::read_to_string(&file).unwrap();
    let mut source = String::new();
    for row in ROLES.lines() {
        let mut fields = row.split_ascii_whitespace();
        let path = fields.next().unwrap();
        // Sibling codecs can share a leaf module with their own local types.
        let shared = path == "src/reference.rs"
            && root.contains(&format!("#[path = \"../{}\"]", &path[4..]))
            || Path::new(&file)
                .parent()
                .and_then(|parent| Path::new(path).strip_prefix(parent).ok())
                .is_some_and(|name| root.contains(&format!("#[path = \"{}\"]", name.display())));
        if (path == file || path.starts_with(&directory) || shared) && fields.next() != Some("test")
        {
            source.push_str(&production_codec_source(&fs::read_to_string(path).unwrap()));
            source.push('\n');
        }
    }
    for module in ["input", "scalar"] {
        if source.contains(&format!("crate::{module}::")) {
            let shared = fs::read_to_string(format!("src/{module}.rs")).unwrap();
            source.push_str(&production_codec_source(&shared));
            source.push('\n');
        }
    }
    source
}

pub(super) fn check_codec(codec: &str, declarations: &[&str], forbidden: &[&str]) -> String {
    let source = production(codec);
    for declaration in declarations {
        assert_eq!(
            source.matches(declaration).count(),
            1,
            "{codec}: {declaration}"
        );
    }
    for marker in forbidden {
        assert!(!source.contains(marker), "{codec}: {marker}");
    }
    source
}

#[test]
fn comment_storage_routing_and_encoding() {
    let source = check_codec(
        "text/comment_storage",
        &[
            "const TEXT_FIELD: u32 = 1;",
            "const CREATION_DATE_FIELD: u32 = 2;",
            "const AUTHOR_FIELD: u32 = 3;",
            "const REPLIES_FIELD: u32 = 4;",
            "const STORAGE_UUID_FIELD: u32 = 5;",
            "pub trait CommentStorageVisitor",
            "pub fn decode_comment_storage_archive(",
            "pub fn decode_comment_storage_archive_with_report(",
            "pub fn decode_comment_storage_archive_with_visitor<'source>(",
            "pub fn decode_comment_storage_with_visitor<'source>(",
            "pub fn visit_comment_storage_replies<'source, F>(",
        ],
        &[
            "prost",
            ".encode(",
            "pub fn encode_comment_storage_archive",
            "pub fn to_owned_comment_storage",
        ],
    );
    // The direct leaf writer has one caller-buffered encoder after preflight.
    assert_eq!(source.matches("try_encode_bounded").count(), 1);
    assert!(
        !source
            .replace("try_encode_bounded", "")
            .contains("try_encode")
    );
    assert!(!production_codec_has_forbidden_public_function(
        &source,
        &["encode", "serialize", "to_owned", "write"],
    ));
}

fn production_codec_has_forbidden_public_function(
    source: &str,
    forbidden_name_fragments: &[&str],
) -> bool {
    source.lines().any(|line| {
        let declaration = line.trim_start();
        let Some(signature) = declaration.strip_prefix("pub fn ") else {
            return false;
        };
        let name = signature
            .split(|character: char| !character.is_ascii_alphanumeric() && character != '_')
            .next()
            .unwrap_or_default();
        // These comment-storage leaf operations are reviewed, strict,
        // fallible codec boundaries.  The canonical constructor is bounded
        // and generated-free; the text operations preserve source spans.
        // Keep the historical broad `write` ratchet for every other public
        // codec entry point.
        if matches!(
            name,
            "prepare_comment_storage_reply_rewrite"
                | "prepare_comment_storage_lifecycle_rewrite"
                | "rewrite_comment_storage_lifecycle"
                | "prepare_comment_storage_leaf_text_rewrite"
                | "prepare_comment_storage_leaf_text_rewrite_with_fingerprint"
                | "prepare_comment_storage_text_rewrite"
                | "rewrite_comment_storage_leaf_text"
                | "rewrite_comment_storage_text"
                | "prepare_comment_storage_leaf_write"
                | "canonical_comment_storage_leaf"
                | "rewrite_comment_storage_leaf"
                | "canonical_comment_storage_leaf_from_values"
        ) {
            return false;
        }
        forbidden_name_fragments
            .iter()
            .any(|fragment| name.contains(fragment))
    })
}

#[test]
fn drawable_parent_routing_and_encoding() {
    check_codec(
        "drawable/parent",
        &[
            "const DRAWABLE_PARENT_FIELD: u32 = 2;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "pub struct DrawableParentSnapshot",
            "pub fn decode_parent(",
            "decode_lazy_view",
            "litchi_iwa_protos::buffa_drawable_parent_generated::",
            "fn preflight_reference(",
        ],
        &["try_encode", ".encode("],
    );
}

#[test]
fn drawable_container_routing_and_encoding() {
    let source = check_codec(
        "drawable/container",
        &[
            "const CONTAINER_PARENT_FIELD: u32 = 2;",
            "const CONTAINER_CHILDREN_FIELD: u32 = 3;",
            "const GROUP_SUPER_FIELD: u32 = 1;",
            "const GROUP_CHILDREN_FIELD: u32 = 2;",
            "pub struct ReferenceSnapshot",
            "pub fn decode_container_references(",
            "pub fn decode_group_references(",
            "fn preflight_reference(",
        ],
        &["try_encode", ".encode("],
    );
    assert_eq!(source.matches("decode_lazy_view(source)").count(), 2);
}

#[test]
fn image_adjustments_routing_and_encoding() {
    check_codec(
        "drawable/image_adjustments",
        &[
            "const IMAGE_ADJUSTMENTS_FIELD: u32 = 14;",
            "const EXPOSURE_FIELD: u32 = 1;",
            "const SATURATION_FIELD: u32 = 2;",
            "const ENHANCE_FIELD: u32 = 13;",
            "pub fn decode_image_adjustments(",
            "pub fn prepare_image_adjustments_rewrite<'source>(",
            "pub fn rewrite_image_adjustments(",
        ],
        &["try_encode", ".encode(", "RepeatedView", "prost"],
    );
}

#[test]
fn movie_playback_routing_and_encoding() {
    check_codec(
        "drawable/movie_playback",
        &[
            "const SUPER_FIELD: u32 = 1;",
            "const START_FIELD: u32 = 3;",
            "const END_FIELD: u32 = 4;",
            "const POSTER_FIELD: u32 = 5;",
            "const LEGACY_LOOP_FIELD: u32 = 6;",
            "const VOLUME_FIELD: u32 = 7;",
            "const MODERN_LOOP_FIELD: u32 = 24;",
            "const MAX_RECURSION: u32 = 64;",
            "pub fn decode_movie_playback(",
            "pub fn decode_movie_playback_with_report(",
            "pub fn prepare_movie_playback_rewrite<'source>(",
            "pub fn rewrite_movie_playback(",
            "fn force_buffa(",
            "decode_lazy_view(source)",
        ],
        &["try_encode", ".encode(", "RepeatedView", "prost"],
    );
}

#[test]
fn theme_routing_and_encoding() {
    check_codec(
        "theme/archive",
        &[
            "const THEME_SUPER_FIELD: u32 = 1;",
            "const LEGACY_STYLESHEET_FIELD: u32 = 1;",
            "const THEME_IDENTIFIER_FIELD: u32 = 3;",
            "const DOCUMENT_STYLESHEET_FIELD: u32 = 4;",
            "const OLD_PRESET_UUIDS_FIELD: u32 = 5;",
            "const NEW_PRESET_UUIDS_FIELD: u32 = 6;",
            "const COLOR_PRESETS_FIELD: u32 = 10;",
            "const DRAWING_PRESETS_FIELD: u32 = 100;",
            "const TEXT_PRESETS_FIELD: u32 = 110;",
            "const CHART_PRESETS_FIELD: u32 = 120;",
            "const TABLE_PRESETS_FIELD: u32 = 200;",
            "const APPLICATION_PRESETS_FIELD: u32 = 210;",
            "const MAX_AUTOMATIC_LIMIT: usize = 64 * 1024 * 1024;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
            "const EXTENSION_FIELDS: [u32; 5] = [",
        ],
        &["try_encode", "RepeatedView"],
    );
    assert!(include_str!("../../src/theme/mod.rs").contains("pub mod archive;"));
}
