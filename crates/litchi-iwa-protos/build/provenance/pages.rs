use std::{error::Error, fs, path::Path};

use sha2::{Digest, Sha256};

pub(super) fn enforce_pages_drawable_order_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const Z_ORDER: &str =
        "message DrawablesZOrderArchive {\n  repeated .TSP.Reference drawables = 1;\n}";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message PagesDrawableOrderReferenceArchive {\n\
required uint64 identifier = 1;\n\
optional int32 deprecated_type = 2;\n\
optional bool deprecated_is_external = 3;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_pages_drawable_order_generated {",
        "\"/buffa-pages-drawable-order/iwa_pages_drawable_order_buffa_protos.rs\"",
    ];
    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let tp = fs::read_to_string(proto_directory.join("TPArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TPDrawableOrderReferenceArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let lib = fs::read_to_string("src/lib.rs")?;
    if tsp.matches(REFERENCE).count() != 1
        || tp.matches(Z_ORDER).count() != 1
        || projection_schema != PROJECTION_SCHEMA
        || projection.contains("repeated ")
        || projection.len() > 1024
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived Pages drawable-order projection/codec drifted from TP/TSP references, exposed repeated owned storage, or added Prost/production encoding"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_pages_section_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const CANONICAL_FIELDS: [&str; 12] = [
        "optional bool inherit_previous_header_footer = 17;",
        "optional bool section_template_first_page_different = 18;",
        "optional bool section_template_even_odd_pages_different = 19;",
        "optional uint32 section_start_kind = 20;",
        "optional uint32 section_page_number_kind = 21;",
        "optional uint32 section_page_number_start = 22;",
        "optional .TSP.Reference first_section_template_page = 23;",
        "optional .TSP.Reference even_section_template_page = 24;",
        "optional .TSP.Reference odd_section_template_page = 25;",
        "optional string name = 26;",
        "optional bool section_template_first_page_hides_header_footer = 28;",
        "optional .TSP.Reference user_defined_guide_storage = 29;",
    ];
    const PAGINATION_PROJECTION: &str = "message PagesSectionPaginationArchive {\n  optional uint32 section_start_kind = 20;\n  optional uint32 section_page_number_kind = 21;\n  optional uint32 section_page_number_start = 22;\n}";
    const SETTINGS_PROJECTION: &str = "message PagesSectionSettingsArchive {\n  optional bool inherit_previous_header_footer = 17;\n  optional bool section_template_first_page_different = 18;\n  optional bool section_template_even_odd_pages_different = 19;\n  optional uint32 section_start_kind = 20;\n  optional uint32 section_page_number_kind = 21;\n  optional uint32 section_page_number_start = 22;\n  optional .LitchiIwaProjection.Reference first_section_template_page = 23;\n  optional .LitchiIwaProjection.Reference even_section_template_page = 24;\n  optional .LitchiIwaProjection.Reference odd_section_template_page = 25;\n  optional string name = 26;\n  optional bool section_template_first_page_hides_header_footer = 28;\n  optional .LitchiIwaProjection.Reference user_defined_guide_storage = 29;\n}";
    const REFERENCE_PROJECTION: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";

    let pages = fs::read_to_string(proto_directory.join("TPArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("TPSectionArchive.proto"))?;
    if !CANONICAL_FIELDS
        .iter()
        .all(|declaration| pages.matches(declaration).count() == 1)
        || projection.matches(PAGINATION_PROJECTION).count() != 1
        || projection.matches(SETTINGS_PROJECTION).count() != 1
        || projection.matches(REFERENCE_PROJECTION).count() != 1
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
    {
        return Err(
            "derived Pages section projections drifted from TP.SectionArchive fields 17--29 (excluding 27), exceeded their 2 KiB source budget, introduced generated repeated storage, or added Prost/generated production encoding"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_pages_section_background_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_PROJECTION_DIGEST: &str =
        "0a6f03a7046c285e431953b8752096a1f0117206724b561da294c64092aa9cfc";
    const SECTION_FIELD: &str = "optional .TSD.FillArchive background_fill = 30;";
    const FILL_FIELDS: [&str; 3] = [
        "optional .TSP.Color color = 1;",
        "optional .TSD.GradientArchive gradient = 2;",
        "optional .TSD.ImageFillArchive image = 3;",
    ];
    const COLOR_FIELDS: [&str; 6] = [
        "required .TSP.Color.ColorModel model = 1;",
        "optional float r = 3;",
        "optional float g = 4;",
        "optional float b = 5;",
        "optional float a = 6 [default = 1];",
        "optional .TSP.Color.RGBColorSpace rgbspace = 12;",
    ];

    let pages = fs::read_to_string(proto_directory.join("TPArchives.proto"))?;
    let drawing = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let common = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TPSectionBackgroundArchive.proto"))?;
    let projection_digest = Sha256::digest(projection.as_bytes())
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    if pages.matches(SECTION_FIELD).count() != 1
        || !FILL_FIELDS.iter().all(|field| drawing.contains(field))
        || !COLOR_FIELDS
            .iter()
            .all(|field| common.matches(field).count() == 1)
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || projection_digest != EXPECTED_PROJECTION_DIGEST
    {
        return Err("Pages section-background projection/codec drifted from TP field 30, TSD Fill fields 1--3, or TSP Color fields 1/3--6/12; exceeded its source budget, introduced repeated storage, Prost, or generated production encoding".into());
    }
    Ok(())
}

pub(super) fn enforce_pages_body_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const TP_FIELDS: [&str; 15] = [
        "required .TSA.DocumentArchive super = 15;",
        "optional .TSP.Reference body_storage = 4;",
        "optional .TSP.Reference section = 5;",
        "optional .TSP.Reference settings = 7;",
        "optional float page_width = 30;",
        "optional float page_height = 31;",
        "optional float left_margin = 32;",
        "optional float right_margin = 33;",
        "optional float top_margin = 34;",
        "optional float bottom_margin = 35;",
        "optional float header_margin = 36;",
        "optional float footer_margin = 37;",
        "optional float page_scale = 38;",
        "optional bool lays_out_body_vertically = 39;",
        "optional uint32 orientation = 42 [default = 0];",
    ];
    const TP_SETTINGS_FIELDS: [&str; 10] = [
        "optional bool body = 1 [default = true];",
        "optional bool headers = 2 [default = true];",
        "optional bool footers = 3 [default = true];",
        "optional bool hyphenation = 9 [default = false];",
        "optional bool use_ligatures = 10 [default = false];",
        "optional .TP.SettingsArchive.FootnoteKind footnote_kind = 30;",
        "optional .TP.SettingsArchive.FootnoteFormat footnote_format = 31;",
        "optional .TP.SettingsArchive.FootnoteNumbering footnote_numbering = 32;",
        "optional int32 footnote_gap = 33;",
        "optional bool facing_pages = 34 [default = false];",
    ];
    const TSWP_BOUNDARY: &str = "message ObjectAttribute {\n    required uint32 character_index = 1;\n    optional .TSP.Reference object = 2;\n  }";
    const PROJECTION_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const PROJECTION_DOCUMENT: &str = "message PagesDocumentBodyArchive {\n  optional .LitchiIwaProjection.Reference body_storage = 4;\n  optional .LitchiIwaProjection.Reference initial_section = 5;\n  optional .LitchiIwaProjection.Reference settings = 7;\n  optional float page_width = 30;\n  optional float page_height = 31;\n  optional float left_margin = 32;\n  optional float right_margin = 33;\n  optional float top_margin = 34;\n  optional float bottom_margin = 35;\n  optional float header_margin = 36;\n  optional float footer_margin = 37;\n  optional float page_scale = 38;\n  optional bool lays_out_body_vertically = 39;\n  optional uint32 orientation = 42 [default = 0];\n}";
    const PROJECTION_SETTINGS: &str = "message PagesSettingsArchive {\n  optional bool body = 1 [default = true];\n  optional bool headers = 2 [default = true];\n  optional bool footers = 3 [default = true];\n  optional bool hyphenation = 9 [default = false];\n  optional bool use_ligatures = 10 [default = false];\n  optional int32 footnote_kind = 30;\n  optional int32 footnote_format = 31;\n  optional int32 footnote_numbering = 32;\n  optional int32 footnote_gap = 33;\n  optional bool facing_pages = 34 [default = false];\n}";
    const PROJECTION_BOUNDARY: &str = "message PagesSectionBoundaryEntry {\n  required uint32 character_index = 1;\n  optional .LitchiIwaProjection.Reference section = 2;\n}";

    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let pages = fs::read_to_string(proto_directory.join("TPArchives.proto"))?;
    let text = fs::read_to_string(proto_directory.join("TSWPArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("TPDocumentBodyArchive.proto"))?;
    if tsp.matches(TSP_REFERENCE).count() != 1
        || !TP_FIELDS
            .iter()
            .all(|declaration| pages.matches(declaration).count() == 1)
        || !TP_SETTINGS_FIELDS
            .iter()
            .all(|declaration| pages.matches(declaration).count() == 1)
        || text.matches(TSWP_BOUNDARY).count() != 1
        || projection.matches(PROJECTION_REFERENCE).count() != 1
        || projection.matches(PROJECTION_DOCUMENT).count() != 1
        || projection.matches(PROJECTION_SETTINGS).count() != 1
        || projection.matches(PROJECTION_BOUNDARY).count() != 1
        || projection.len() > 3 * 1024
        || projection.contains("repeated ")
    {
        return Err(
            "derived Pages body/layout/settings projection or codec drifted from canonical TP/TSWP/TSP fields, exceeded its 3 KiB source budget, introduced generated repeated storage, or added production encoding"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_pages_media_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const MOVIE_AUDIO_ONLY: &str = "optional bool audioOnly = 9;";
    const MOVIE_IS_LIVE_VIDEO: &str = "optional bool is_live_video = 30 [default = false];";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\npackage LitchiIwaProjection;\nmessage MovieAudioFlagArchive {\noptional bool audio_only = 9;\noptional bool is_live_video = 30;\n}";

    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSDMovieAudioFlagArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    if tsd.matches(MOVIE_AUDIO_ONLY).count() != 1
        || tsd.matches(MOVIE_IS_LIVE_VIDEO).count() != 1
        || projection_schema != PROJECTION_SCHEMA
        || projection.len() > 1024
        || projection.contains("repeated ")
    {
        return Err("Pages media projection/codec drifted from TSD.MovieArchive audioOnly/is_live_video flags, exceeded its source budget, introduced repeated storage, or added production Prost/encoding".into());
    }
    Ok(())
}

pub(super) fn enforce_pages_movie_caption_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = r#"message Reference {
  required uint64 identifier = 1;
  optional int32 deprecated_type = 2;
  optional bool deprecated_is_external = 3;
}"#;
    const DRAWABLE_FIELDS: [&str; 1] = ["optional .TSP.Reference parent = 2;"];
    const SHAPE_FIELDS: [&str; 2] = [
        "required .TSD.DrawableArchive super = 1;",
        "optional .TSP.Reference style = 2;",
    ];
    const SHAPE_INFO_FIELDS: [&str; 4] = [
        "required .TSD.ShapeArchive super = 1;",
        "optional .TSP.Reference deprecated_storage = 2 [deprecated = true];",
        "optional .TSP.Reference owned_storage = 4;",
        "optional bool is_text_box = 6;",
    ];
    const CAPTION_INFO_FIELDS: [&str; 3] = [
        "required .TSWP.ShapeInfoArchive super = 1;",
        "optional .TSP.Reference placement = 2;",
        "optional .TSD.CaptionOrTitleKind childInfoKind = 3;",
    ];
    const PROJECTION_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n}";
    const PROJECTION_DRAWABLE: &str =
        "message DrawableArchive {\n  optional .LitchiIwaProjection.Reference parent = 2;\n}";
    const PROJECTION_SHAPE: &str = "message ShapeArchive {\n  required .LitchiIwaProjection.DrawableArchive super = 1;\n  optional .LitchiIwaProjection.Reference style = 2;\n}";
    const PROJECTION_SHAPE_INFO: &str = "message ShapeInfoArchive {\n  required .LitchiIwaProjection.ShapeArchive super = 1;\n  optional .LitchiIwaProjection.Reference deprecated_storage = 2;\n  optional .LitchiIwaProjection.Reference owned_storage = 4;\n  optional bool is_text_box = 6;\n}";
    const PROJECTION_CAPTION_INFO: &str = "message CaptionInfoArchive {\n  required .LitchiIwaProjection.ShapeInfoArchive super = 1;\n  optional .LitchiIwaProjection.Reference placement = 2;\n  optional int32 child_info_kind = 3;\n}";

    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let tsd_commands = fs::read_to_string(proto_directory.join("TSDCommandArchives.proto"))?;
    let tswp = fs::read_to_string(proto_directory.join("TSWPArchives.proto"))?;
    let tsa = fs::read_to_string(proto_directory.join("TSAArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("TPMovieCaptionArchive.proto"))?;
    let drawable_block = tsd
        .split_once("message DrawableArchive {")
        .and_then(|(_, remainder)| remainder.split_once("\n}"))
        .map_or("", |(body, _)| body);
    let shape_block = tsd
        .split_once("message ShapeArchive {")
        .and_then(|(_, remainder)| remainder.split_once("\n}"))
        .map_or("", |(body, _)| body);
    let projection_digest = Sha256::digest(projection.as_bytes())
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    if tsp.matches(TSP_REFERENCE).count() != 1
        || tsd.matches("message DrawableArchive {").count() != 1
        || !DRAWABLE_FIELDS
            .iter()
            .all(|field| drawable_block.matches(field).count() == 1)
        || tsd.matches("message ShapeArchive {").count() != 1
        || !SHAPE_FIELDS
            .iter()
            .all(|field| shape_block.matches(field).count() == 1)
        || !SHAPE_INFO_FIELDS
            .iter()
            .all(|field| tswp.matches(field).count() == 1)
        || !CAPTION_INFO_FIELDS
            .iter()
            .all(|field| tsa.matches(field).count() == 1)
        || tsd_commands.matches("enum CaptionOrTitleKind {").count() != 1
        || projection.matches(PROJECTION_REFERENCE).count() != 1
        || projection.matches(PROJECTION_DRAWABLE).count() != 1
        || projection.matches(PROJECTION_SHAPE).count() != 1
        || projection.matches(PROJECTION_SHAPE_INFO).count() != 1
        || projection.matches(PROJECTION_CAPTION_INFO).count() != 1
        || projection.len() > 4 * 1024
        || projection.contains("repeated ")
        || projection_digest != "c1c8f7131f4362794811e0ce396769a37c61175d10befb63886b4a76109c6e7c"
    {
        return Err("Pages movie-caption projection/codec drifted from TSA/TSWP/TSD/TSP fields, exceeded its source budget, introduced repeated storage, Prost, or generated production encoding".into());
    }
    Ok(())
}

pub(super) fn enforce_pages_footnote_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_PROJECTION_DIGEST: &str =
        "6a8b19d679e9cb331764f537b9e342943f1e08860784284ad176016b4fcddde4";
    const TEXTUAL_FIELDS: [&str; 2] = [
        "optional string string_equivalent = 1;",
        "optional .TSWP.TextualAttachmentArchive.Kind kind = 2;",
    ];
    const TSP_REFERENCE: &str = r#"message Reference {
  required uint64 identifier = 1;
  optional int32 deprecated_type = 2;
  optional bool deprecated_is_external = 3;
}"#;
    const TSWP_TEXTUAL: &str = "message TextualAttachmentArchive {\n  enum Kind {\n    kKindPageNumber = 0;\n    kKindPageCount = 1;\n    kKindFootnoteMark = 2;\n  }\n  optional string string_equivalent = 1;\n  optional .TSWP.TextualAttachmentArchive.Kind kind = 2;\n}";
    const TSWP_FOOTNOTE: &str = "message FootnoteReferenceAttachmentArchive {\n  optional .TSWP.TextualAttachmentArchive super = 1;\n  optional .TSP.Reference contained_storage = 2;\n  optional string custom_mark_string = 3;\n}";
    const PROJECTION_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const PROJECTION_TEXTUAL: &str = "message TextualAttachmentArchive {\n  optional string string_equivalent = 1;\n  optional int32 kind = 2;\n}";
    const PROJECTION_FOOTNOTE: &str = "message FootnoteReferenceAttachmentArchive {\n  optional .LitchiIwaProjection.TextualAttachmentArchive super = 1;\n  optional .LitchiIwaProjection.Reference contained_storage = 2;\n  optional string custom_mark_string = 3;\n}";

    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let text = fs::read_to_string(proto_directory.join("TSWPArchives.proto"))?;
    let projection = fs::read_to_string(
        projection_directory.join("TSWPFootnoteReferenceAttachmentArchive.proto"),
    )?;
    let projection_digest = Sha256::digest(projection.as_bytes())
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    if tsp.matches(TSP_REFERENCE).count() != 1
        || text.matches(TSWP_TEXTUAL).count() != 1
        || !TEXTUAL_FIELDS
            .iter()
            .all(|field| text.matches(field).count() == 1)
        || text.matches(TSWP_FOOTNOTE).count() != 1
        || projection.matches(PROJECTION_REFERENCE).count() != 1
        || projection.matches(PROJECTION_TEXTUAL).count() != 1
        || projection.matches(PROJECTION_FOOTNOTE).count() != 1
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || projection_digest != EXPECTED_PROJECTION_DIGEST
    {
        return Err("Pages footnote projection/codec drifted from TSWP textual-attachment/reference fields, exceeded its source budget, introduced repeated storage, Prost, or generated production encoding".into());
    }
    Ok(())
}

pub(super) fn enforce_pages_footnote_marker_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_PROJECTION_DIGEST: &str =
        "12cd2d1186d8c0241c6439085c5d0b911fde6ecd5dec759626a2d94dceca3c15";
    const TSWP_TEXTUAL: &str = "message TextualAttachmentArchive {\n  enum Kind {\n    kKindPageNumber = 0;\n    kKindPageCount = 1;\n    kKindFootnoteMark = 2;\n  }\n  optional string string_equivalent = 1;\n  optional .TSWP.TextualAttachmentArchive.Kind kind = 2;\n}";
    const PROJECTION: &str = "syntax = \"proto2\";\n\npackage LitchiIwaProjection;\n\nmessage TextualAttachmentArchive {\n  optional string string_equivalent = 1;\n  optional int32 kind = 2;\n}";

    let text = fs::read_to_string(proto_directory.join("TSWPArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSWPTextualAttachmentArchive.proto"))?;
    let projection_digest = Sha256::digest(projection.as_bytes())
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    if text.matches(TSWP_TEXTUAL).count() != 1
        || projection.matches(PROJECTION).count() != 1
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || projection_digest != EXPECTED_PROJECTION_DIGEST
    {
        return Err("Pages footnote-marker projection/codec drifted from TSWP TextualAttachmentArchive fields, exceeded its source budget, introduced repeated storage, Prost, or generated production encoding".into());
    }
    Ok(())
}
