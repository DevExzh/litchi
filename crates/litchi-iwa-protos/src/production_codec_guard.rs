//! Production codec inventory and regression tests.

#[path = "production_codec_guard/source.rs"]
pub(crate) mod source;

#[cfg(test)]
mod tests {
    use super::source::{has_forbidden_codec_marker, production_codec_source};

    const FOCUSED_CODECS: &[(&str, &str)] = &[
        ("archive", include_str!("archive_codec.rs")),
        ("text_storage", include_str!("text_storage_codec.rs")),
        ("comment_storage", include_str!("comment_storage_codec.rs")),
        (
            "comment_storage_lifecycle",
            include_str!("comment_storage_codec/lifecycle.rs"),
        ),
        (
            "group_node_category",
            include_str!("group_node_category_codec.rs"),
        ),
        (
            "keynote_document",
            include_str!("keynote_document_codec.rs"),
        ),
        (
            "keynote_chart_caption",
            include_str!("keynote_chart_caption_codec.rs"),
        ),
        (
            "keynote_movie_caption",
            include_str!("keynote_movie_caption_codec.rs"),
        ),
        ("movie_playback", include_str!("movie_playback_codec.rs")),
        (
            "keynote_movie_geometry",
            include_str!("keynote_movie_geometry_codec.rs"),
        ),
        (
            "keynote_chart_legend",
            include_str!("keynote_chart_legend_codec.rs"),
        ),
        (
            "chart_arrangement",
            include_str!("chart_arrangement_codec.rs"),
        ),
        ("chart_metadata", include_str!("chart_metadata_codec.rs")),
        ("chart_data", include_str!("chart_data_codec.rs")),
        ("chart_style", include_str!("chart_style_codec.rs")),
        (
            "chart_style_merge",
            include_str!("chart_style_codec/merge.rs"),
        ),
        ("shape_style", include_str!("shape_style_codec.rs")),
        (
            "shape_style_native",
            include_str!("shape_style_codec/native.rs"),
        ),
        (
            "chart_data_rewrite",
            include_str!("chart_data_codec/rewrite.rs"),
        ),
        (
            "chart_grid_creation",
            include_str!("chart_grid_creation_codec.rs"),
        ),
        (
            "keynote_chart_title",
            include_str!("keynote_chart_title_codec.rs"),
        ),
        (
            "keynote_chart_axis_title",
            include_str!("keynote_chart_axis_title_codec.rs"),
        ),
        (
            "keynote_chart_axis_value_settings",
            include_str!("keynote_chart_axis_value_settings_codec.rs"),
        ),
        (
            "keynote_placeholder_text",
            include_str!("keynote_placeholder_text_codec.rs"),
        ),
        (
            "keynote_speaker_notes",
            include_str!("keynote_speaker_notes_codec.rs"),
        ),
        (
            "keynote_slide_number",
            include_str!("keynote_slide_number_codec.rs"),
        ),
        (
            "keynote_soundtrack_settings",
            include_str!("keynote_soundtrack_settings_codec.rs"),
        ),
        ("keynote_media", include_str!("keynote_media_codec.rs")),
        (
            "keynote_media_lifecycle",
            include_str!("keynote_media_lifecycle_codec.rs"),
        ),
        (
            "keynote_media_lifecycle_node_cache",
            include_str!("keynote_media_lifecycle_codec/node_cache.rs"),
        ),
        (
            "keynote_slide_transition",
            include_str!("keynote_slide_transition_codec.rs"),
        ),
        (
            "keynote_slide_background",
            include_str!("keynote_slide_background_codec.rs"),
        ),
        ("keynote_show", include_str!("keynote_show_codec.rs")),
        ("numbers_names", include_str!("numbers_names_codec.rs")),
        (
            "numbers_sheet_order",
            include_str!("numbers_sheet_order_codec.rs"),
        ),
        (
            "numbers_table_header_settings",
            include_str!("numbers_table_header_settings_codec.rs"),
        ),
        (
            "numbers_table_title",
            include_str!("numbers_table_title_codec.rs"),
        ),
        (
            "numbers_table_cell_storage",
            include_str!("numbers_table_cell_storage_codec.rs"),
        ),
        (
            "numbers_table_cell_dependency",
            include_str!("numbers_table_cell_dependency_codec.rs"),
        ),
        (
            "numbers_table_cell_dependency_inbound",
            include_str!("numbers_table_cell_dependency_codec/inbound.rs"),
        ),
        (
            "numbers_table_cell_dependency_removal",
            include_str!("numbers_table_cell_dependency_codec/removal.rs"),
        ),
        (
            "package_metadata",
            include_str!("package_metadata_codec.rs"),
        ),
        (
            "package_metadata_component_removal",
            include_str!("package_metadata_codec/component_removal.rs"),
        ),
        ("numbers_formula", include_str!("numbers_formula_codec.rs")),
        ("table_info", include_str!("table_info_codec.rs")),
        ("pages_section", include_str!("pages_section_codec.rs")),
        (
            "pages_header_footer",
            include_str!("pages_header_footer_codec.rs"),
        ),
        (
            "pages_section_background",
            include_str!("pages_section_background_codec.rs"),
        ),
        ("pages_body", include_str!("pages_body_codec.rs")),
        (
            "pages_hidden_state",
            include_str!("pages_hidden_state_codec.rs"),
        ),
        ("pages_media", include_str!("pages_media_codec.rs")),
        ("drawable_parent", include_str!("drawable_parent_codec.rs")),
        (
            "pages_movie_caption",
            include_str!("pages_movie_caption_codec.rs"),
        ),
        ("pages_footnote", include_str!("pages_footnote_codec.rs")),
        (
            "pages_footnote_marker",
            include_str!("pages_footnote_marker_codec.rs"),
        ),
        (
            "pages_page_layout",
            include_str!("pages_page_layout_codec.rs"),
        ),
        (
            "pages_document_settings",
            include_str!("pages_document_settings_codec.rs"),
        ),
    ];

    #[test]
    fn ratchet_rejects_test_only_prost_oracle() {
        let source = r#"
pub fn decode_projection(source: &[u8]) {
    let _ = source;
}

#[cfg(test)]
mod oracle {
    use prost::Message as _;

    fn canonical_fixture(bytes: &[u8]) {
        let _ = fixture::Archive::decode(bytes);
        let _ = fixture::Archive::default().encode_to_vec();
        let _ = fixture::ArchiveOwnedView::decode(bytes);
    }
}
"#;

        assert!(has_forbidden_codec_marker(source));
        assert!(production_codec_source(source).contains("decode_projection"));
        assert!(!production_codec_source(source).contains("canonical_fixture"));
    }

    #[test]
    fn production_ratchet_ignores_cfg_test_items_before_production() {
        let source = r###"
#[cfg(test)]
fn early_oracle() {
    let _fixture = br##"{ prost::Message::decode encode_to_vec }"##;
}

pub fn decode_projection(source: &[u8]) {
    let _ = source;
}

#[cfg(test)]
mod trailing_oracle {}
"###;

        let production = production_codec_source(source);
        assert!(!has_forbidden_codec_marker(source));
        assert!(production.contains("decode_projection"));
        assert!(!production.contains("early_oracle"));
        assert!(!production.contains("trailing_oracle"));
    }

    #[test]
    fn production_ratchet_ignores_cfg_test_items_with_trailing_comments() {
        let source = r###"
#[cfg(test)] // The oracle is never part of a production build.
mod line_commented_oracle {
    use buffa::Message as _;
}

#[cfg(test)] /* A block comment may continue below the attribute.
*/
fn block_commented_oracle() {
    let _ = fixture::Archive::decode(&[]);
}

pub fn decode_projection(source: &[u8]) {
    let _ = source;
}
"###;

        let production = production_codec_source(source);
        assert!(!has_forbidden_codec_marker(source));
        assert!(production.contains("decode_projection"));
        assert!(!production.contains("line_commented_oracle"));
        assert!(!production.contains("block_commented_oracle"));
    }

    #[test]
    fn production_ratchet_masks_equivalent_test_only_cfg_forms() {
        let source = r###"
#[ cfg ( any ( test ) )]
fn spaced_oracle() {
    let _ = prost::Message::decode(&[]);
}

#[cfg(
    all(
        test,
        feature = "differential"
    )
)]
fn multiline_oracle() {
    let _ = prost::Message::decode(&[]);
}

#[cfg(any(test, feature = "production"))]
fn feature_oracle() {
    let _ = prost::Message::decode(&[]);
}
"###;

        let production = production_codec_source(source);
        assert!(!production.contains("spaced_oracle"));
        assert!(!production.contains("multiline_oracle"));
        assert!(production.contains("feature_oracle"));
        assert!(has_forbidden_codec_marker(source));
    }

    #[test]
    fn production_ratchet_keeps_items_after_interspersed_cfg_test() {
        let source = r###"
#[cfg(test)]
mod early_oracle {
    use prost::Message as _;
}

use prost::Message as _;

pub fn decode_projection(source: &[u8]) {
    let _ = fixture::Archive::decode(source);
}
"###;

        let production = production_codec_source(source);
        assert!(production.contains("decode_projection"));
        assert!(has_forbidden_codec_marker(source));
    }

    #[test]
    fn production_slicer_handles_character_literals_in_test_items() {
        let source = r###"
#[cfg(test)]
fn fixture_with_wire_literals() {
    let open = b'{';
    let escaped = '\'';
    let newline = '\\n';
    let _ = (open, escaped, newline);
}

pub fn decode_projection(source: &[u8]) {
    let _ = source;
}

#[cfg(test)]
mod oracle {
    fn nested() {
        let close = '}';
        let _ = close;
    }
}
"###;

        let production = production_codec_source(source);
        assert!(production.contains("decode_projection"));
        assert!(!production.contains("fixture_with_wire_literals"));
        assert!(!production.contains("nested"));
    }

    #[test]
    fn production_ratchet_rejects_prost_decode_and_encode() {
        let source = r#"
use prost::Message as _;

pub fn decode_projection(source: &[u8]) {
    let _ = fixture::Archive::decode(source);
    let _ = fixture::Archive::default().encode_to_vec();
}

#[cfg(test)]
mod tests {}
"#;

        assert!(has_forbidden_codec_marker(source));
    }

    #[test]
    fn production_ratchet_rejects_aliased_prost_import() {
        let source = r#"
use prost as p;
use p::Message as _;

pub fn decode_projection(source: &[u8]) {
    let _ = fixture::Archive::decode(source);
}
"#;

        assert!(has_forbidden_codec_marker(source));
    }

    #[test]
    fn production_ratchet_rejects_generated_buffa_encoder() {
        let source = r#"
pub fn decode_projection(source: &[u8]) {
    let _ = crate::buffa_archive_header_generated::LitchiIwaArchiveHeaderProjection::ArchiveInfo::default().try_encode_to_vec();
    let _ = source;
}

#[cfg(test)]
mod tests {}
"#;

        assert!(has_forbidden_codec_marker(source));
    }

    #[test]
    fn production_ratchet_rejects_generated_buffa_ownership_helpers() {
        let helpers = [
            (
                "generated owned-view wrapper",
                "crate::buffa_archive_header_generated::LitchiIwaArchiveHeaderProjection::ArchiveInfoOwnedView::decode(bytes)",
            ),
            (
                "raw owned view",
                "buffa::OwnedView::<ArchiveView>::decode(bytes)",
            ),
            ("owned-view constructor", "view.from_owned(message)"),
            (
                "owned-message conversion",
                "view.to_owned_from_source(None)",
            ),
            (
                "owned-view handle",
                "crate::buffa_archive_header_generated::LitchiIwaArchiveHeaderProjection::ArchiveInfo::decode_view_handle(bytes)",
            ),
            (
                "owned-view handle with options",
                "crate::buffa_archive_header_generated::LitchiIwaArchiveHeaderProjection::ArchiveInfo::decode_view_handle_with_options(bytes, options)",
            ),
            ("generated byte encoder", "view.encode_to_bytes()"),
            (
                "generated fallible byte encoder",
                "view.try_encode_to_bytes()",
            ),
        ];

        for (name, helper) in helpers {
            let source = format!(
                r#"
pub fn decode_projection(bytes: &[u8]) {{
    let _ = {helper};
}}
"#
            );
            assert!(
                has_forbidden_codec_marker(&source),
                "generated Buffa helper {name} escaped the production ratchet"
            );
        }
    }

    #[test]
    fn production_ratchet_rejects_generated_buffa_eager_decoders() {
        let helpers = [
            (
                "message slice decoder",
                "crate::buffa_archive_header_generated::LitchiIwaArchiveHeaderProjection::ArchiveInfo::decode_from_slice(bytes)",
            ),
            (
                "options slice decoder",
                "options.decode_from_slice::<Archive>(bytes)",
            ),
            ("message merge decoder", "view.merge_from_slice(bytes)"),
            ("reader decoder", "options.decode_reader::<Archive>(reader)"),
            (
                "length-delimited reader decoder",
                "options.decode_length_delimited_reader::<Archive>(reader)",
            ),
            (
                "eager view with options",
                "options.decode_view_with_options::<ArchiveView>(bytes)",
            ),
            (
                "eager message with options",
                "options.decode_with_options::<Archive>(bytes)",
            ),
            (
                "eager message decoder",
                "options.decode::<Archive>(&mut input)",
            ),
            (
                "eager length-delimited message decoder",
                "options.decode_length_delimited::<Archive>(&mut input)",
            ),
            (
                "eager message merge",
                "options.merge::<Archive>(&mut message, &mut input)",
            ),
            (
                "inferred eager message decoder",
                "options.buffa().decode(&mut input)",
            ),
            (
                "inferred eager message merge",
                "options.buffa().merge(&mut message, &mut input)",
            ),
        ];

        for (name, helper) in helpers {
            let source = format!(
                r#"
pub fn decode_projection(bytes: &[u8]) {{
    let _ = {helper};
}}
"#
            );
            assert!(
                has_forbidden_codec_marker(&source),
                "generated Buffa eager helper {name} escaped the production ratchet"
            );
        }
    }

    #[test]
    fn production_ratchet_rejects_lower_level_prost_decode_helpers() {
        let source = r#"
pub fn decode_projection(source: &[u8], message: &mut Message) {
    let _ = message.merge_length_delimited(source);
    let _ = Message::merge_field(message, 1, wire, source, context);
    let _ = Message::encode_raw(message, output);
    let _ = Message::encoded_len(message);
}
"#;

        assert!(has_forbidden_codec_marker(source));
    }

    #[test]
    fn production_ratchet_ignores_markers_in_comments_and_literals() {
        let source = r####"
// prost::Message::decode and OwnedView are documentation examples.
pub fn decode_projection(source: &[u8]) {
    let _ = "prost::Message::decode encode_to_vec OwnedView";
    let _ = br##"crate::buffa_generated::OwnedView"##;
    let _ = source;
}
"####;

        assert!(!has_forbidden_codec_marker(source));
    }

    #[test]
    fn ratchet_rejects_prost_even_with_intervening_comments() {
        let source = r#"
pub fn decode_projection(source: &[u8]) {
    let _ = prost/* a comment */::Message;
    let _ = source;
}
"#;

        assert!(has_forbidden_codec_marker(source));
    }

    #[test]
    fn production_ratchet_allows_private_buffa_encoder() {
        let source = r#"
pub fn encode_projection(value: &Value, output: &mut Vec<u8>) {
    let _ = value.try_encoded_len();
    let _ = projection::Archive::decode_view(source);
    value.try_encode_bounded(4096, output);
}

#[cfg(test)]
mod oracle {
    use buffa::Message as _;

    fn canonical_fixture() {
        let _ = fixture::Archive::default().encode_to_vec();
    }
}
"#;

        assert!(!has_forbidden_codec_marker(source));
    }

    #[test]
    fn focused_codecs_keep_owned_oracles_test_only() {
        for (name, source) in FOCUSED_CODECS {
            assert!(
                !has_forbidden_codec_marker(source),
                "focused codec {name} has a forbidden message operation"
            );
        }
    }

    #[test]
    fn workspace_and_fuzz_manifests_exclude_prost() {
        let here = std::path::Path::new(env!("CARGO_MANIFEST_DIR"));
        let mut manifests = vec![here.join("Cargo.toml")];
        if here.ends_with("crates/litchi-iwa-protos") {
            let crates = here.parent().unwrap();
            manifests.push(crates.join("../Cargo.toml"));
            for entry in std::fs::read_dir(crates).unwrap() {
                let dir = entry.unwrap().path();
                for name in ["Cargo.toml", "fuzz/Cargo.toml"] {
                    let manifest = dir.join(name);
                    if manifest.is_file() {
                        manifests.push(manifest);
                    }
                }
            }
        }
        for path in manifests {
            let source = std::fs::read_to_string(&path).unwrap();
            for line in source.lines() {
                let code = line.split('#').next().unwrap_or_default();
                assert!(
                    !code
                        .split(|c: char| !c.is_ascii_alphanumeric() && c != '_')
                        .any(|token| token == "prost"),
                    "forbidden dependency in {}",
                    path.display()
                );
            }
        }
    }

    #[test]
    fn build_script_tracks_every_codec_source() {
        let build_script = include_str!("../build.rs");
        for (name, _) in FOCUSED_CODECS {
            let source_path = match *name {
                "chart_data_rewrite" => "chart_data_codec/rewrite.rs".to_owned(),
                "shape_style_native" => "shape_style_codec/native.rs".to_owned(),
                "chart_style_merge" => "chart_style_codec/merge.rs".to_owned(),
                "chart_grid_creation" => "chart_grid_creation_codec.rs".to_owned(),
                "comment_storage_lifecycle" => "comment_storage_codec/lifecycle.rs".to_owned(),
                "keynote_media_lifecycle_node_cache" => {
                    "keynote_media_lifecycle_codec/node_cache.rs".to_owned()
                },
                "numbers_table_cell_dependency_inbound" => {
                    "numbers_table_cell_dependency_codec/inbound.rs".to_owned()
                },
                "numbers_table_cell_dependency_removal" => {
                    "numbers_table_cell_dependency_codec/removal.rs".to_owned()
                },
                "package_metadata_component_removal" => {
                    "package_metadata_codec/component_removal.rs".to_owned()
                },
                _ => format!("{name}_codec.rs"),
            };
            let rerun_marker = format!("cargo:rerun-if-changed=src/{source_path}");
            assert!(
                build_script.contains(&rerun_marker),
                "build.rs is missing rerun-if-changed for {source_path}"
            );
        }
    }

    #[test]
    fn build_script_pins_numbers_table_schema_provenance() {
        let build_script = include_str!("../build.rs");
        for marker in [
            "fn proto_message_block<'source>(source: &'source str, name: &str)",
            "fn enforce_numbers_table_data_list_provenance(",
            "const TABLE_DATA_LIST_NATIVE_IDS: [u32; 2] = [6005, 6201];",
            "const TABLE_DATA_LIST_SEGMENT_NATIVE_ID: u32 = 6011;",
            "TST_TABLE_DATA_LIST_DIGEST",
            "TST_TABLE_DATA_LIST_SEGMENT_DIGEST",
            "PROJECTION_TABLE_DATA_LIST_SEGMENT_DIGEST",
            "repeated .TST.TableDataList.ListEntry entries = 3;",
            "required .TSP.Range key_range = 2;",
            "key_range_location: u32,",
            "key_range_length: u32,",
            "3 => visitor.visit_list_entry(decode_table_data_list_entry_in(",
            "enforce_table_cell_storage_projection_budget(",
        ] {
            assert!(
                build_script.contains(marker),
                "build.rs lost Numbers table provenance marker: {marker}"
            );
        }
    }

    #[test]
    fn build_script_pins_pages_native_footnote_routes() {
        let build_script = include_str!("../build.rs");
        for marker in [
            "fn enforce_pages_native_message_provenance(",
            "const ROUTE_DECLARATIONS: [(&str, &str, &str, &str); 9]",
            "const PRODUCTION_ROUTE_MARKERS: [(&str, &str, usize); 17]",
            "let root = root_references_with_limits(components, package.state.source.limits())",
            r"let payload = unique_message_payload(\n            &reference.messages,\n            FOOTNOTE_REFERENCE_MESSAGE_TYPE,",
            r"let marker_payload = unique_message_payload(\n            &marker.messages,\n            TEXTUAL_ATTACHMENT_MESSAGE_TYPE,",
            "let body = find_object(components, body_identifier.get())",
            ".object_mut(native_footnote.reference_identifier.get())",
            ".object_mut(native_footnote.storage_identifier.get())",
            "let marker_identifier = footnote_marker_identifier(",
        ] {
            assert!(
                build_script.contains(marker),
                "build.rs lost Pages native footnote provenance marker: {marker}"
            );
        }
    }

    #[test]
    fn build_script_pins_pages_hidden_state_projection_boundary() {
        let build_script = include_str!("../build.rs");
        let projection = include_str!("buffa-projections/TSTPagesHiddenStateProjection.proto");
        let codec = include_str!("pages_hidden_state_codec.rs");
        let library = include_str!("lib.rs");

        assert_eq!(projection.len(), 3_043);
        assert_eq!(
            projection
                .matches("optional bool needs_to_update_filter_set_for_import = 6;")
                .count(),
            1
        );
        assert!(
            !projection
                .lines()
                .any(|line| line.trim().starts_with("repeated "))
        );
        assert!(!has_forbidden_codec_marker(codec));
        assert!(library.contains("mod buffa_pages_hidden_state_generated {"));

        for marker in [
            "fn enforce_pages_hidden_state_projection_provenance(",
            "const EXPECTED_PROJECTION_BYTES: usize = 3_043;",
            "a95c09076d1d35556287828365a21049f37f839b1289f7f2f591457cf649b713",
            "const EXPECTED_NATIVE_MESSAGE_DIGESTS: [(&str, &str); 13]",
            "const PRIVATE_MODULE_DECLARATION: &str = \"mod buffa_pages_hidden_state_generated {\";",
            "const STRICT_WRAPPER_CALLS: [(&str, &str); 8]",
            "options.buffa().decode_lazy_view(",
            "pub const COLUMN_ROW_UID_MAP_MESSAGE_TYPE: u32 = 6_267;",
            "enforce_pages_hidden_state_projection_budget(",
            "430_432",
            "0b37b70f730c6d4eae37fdbea1ba34831849eea2dca8bcb84ce2fbdbffe1dcf7",
        ] {
            assert!(
                build_script.contains(marker),
                "build.rs lost Pages hidden-state provenance marker: {marker}"
            );
        }
    }

    #[test]
    fn keynote_soundtrack_projection_keeps_canonical_scalar_provenance() {
        let build_script = include_str!("../build.rs");
        let canonical = include_str!("protos/KNArchives.proto");
        let projection = include_str!("buffa-projections/KNSoundtrackSettingsArchive.proto");
        let codec = include_str!("keynote_soundtrack_settings_codec.rs");
        let library = include_str!("lib.rs");

        assert_eq!(
            canonical
                .matches("optional .TSP.Reference soundtrack = 17;")
                .count(),
            1
        );
        for field in [
            "optional double volume = 1;",
            "optional .KN.Soundtrack.SoundtrackMode mode = 2 [default = kKNSoundtrackModePlayOnce];",
            "repeated .TSP.DataReference movie_media = 3;",
        ] {
            assert_eq!(
                canonical.matches(field).count(),
                1,
                "canonical field drifted: {field}"
            );
        }
        assert!(projection.contains("message SoundtrackArchive"));
        assert!(projection.contains("optional double volume = 1;"));
        assert!(projection.contains("optional int32 mode = 2 [default = 0];"));
        assert!(!projection.contains("repeated "));
        assert!(codec.contains("projection::SoundtrackArchiveLazyView"));
        assert!(library.contains("mod buffa_keynote_soundtrack_settings_generated"));

        for marker in [
            "fn enforce_keynote_soundtrack_settings_projection_provenance(",
            "projection.contains(\"repeated \")",
            "enforce_archive_header_projection_budget(&buffa_archive_header_out_directory)?;",
            "enforce_data_reference_projection_budget(&buffa_data_reference_out_directory)?;",
            "enforce_keynote_soundtrack_settings_projection_budget(",
            "enforce_table_cell_exact_budget(",
            "28_015",
            "11caab15dc0c14f5e2018092f13ca9e91e69e1153ae7ec031eee5c7c8205e47c",
        ] {
            assert!(
                build_script.contains(marker),
                "build.rs lost Keynote soundtrack provenance marker: {marker}"
            );
        }
        assert!(
            !build_script
                .contains("458206e0b57d8ec5ae4c3fc706bf793ccd385ab867b7e92ac30d66ab1858b4d3")
        );
    }
}
