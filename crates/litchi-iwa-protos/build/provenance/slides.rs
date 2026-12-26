use std::{error::Error, fs, path::Path};

use super::proto::proto_message_block;

pub(super) fn enforce_keynote_document_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const KN_DOCUMENT: &str = "message DocumentArchive {\n  required .TSA.DocumentArchive super = 3;\n  required .TSP.Reference show = 2;\n  optional .TSP.Reference tables_custom_format_list = 4;\n}";
    const PROJECTION_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const PROJECTION_DOCUMENT: &str =
        "message KeynoteDocumentArchive {\n  required .LitchiIwaProjection.Reference show = 2;\n}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_keynote_document_generated {",
        "\"/buffa-keynote-document/iwa_keynote_document_buffa_protos.rs\"",
    ];

    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let keynote = fs::read_to_string(proto_directory.join("KNArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("KNDocumentArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let expected_projection_schema = [
        "syntax = \"proto2\";",
        "package LitchiIwaProjection;",
        PROJECTION_REFERENCE,
        PROJECTION_DOCUMENT,
    ]
    .join("\n")
    .lines()
    .map(str::trim)
    .collect::<Vec<_>>()
    .join("\n");
    let lib = fs::read_to_string("src/lib.rs")?;
    if tsp.matches(TSP_REFERENCE).count() != 1
        || keynote.matches(KN_DOCUMENT).count() != 1
        || projection.matches(PROJECTION_REFERENCE).count() != 1
        || projection.matches(PROJECTION_DOCUMENT).count() != 1
        || projection_schema != expected_projection_schema
        || projection.len() > 1024
        || projection.contains("repeated ")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived Keynote document/root projection drifted from KN.DocumentArchive.show or TSP.Reference.identifier, exceeded its 1 KiB source budget, lost its hidden module, or introduced generated repeated storage"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_show_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const TSP_SIZE: &str =
        "message Size {\n  required float width = 1;\n  required float height = 2;\n}";
    const KN_SLIDE_TREE: &str = "message SlideTreeArchive {\n  optional .TSP.Reference rootSlideNode = 1 [deprecated = true];\n  repeated .TSP.Reference slides = 2;\n}";
    const KN_SHOW: &str = "message ShowArchive {\n  enum KNShowMode {\n    kKNShowModeNormal = 0;\n    kKNShowModeAutoPlay = 1;\n    kKNShowModeHyperlinksOnly = 2;\n  }\n  optional .TSP.Reference uiState = 1;\n  required .TSP.Reference theme = 2;\n  required .KN.SlideTreeArchive slideTree = 3;\n  required .TSP.Size size = 4;\n  required .TSP.Reference stylesheet = 5;\n  optional bool slideNumbersVisible = 6;\n  optional .TSP.Reference recording = 7;\n  optional bool loop_presentation = 8;\n  optional .KN.ShowArchive.KNShowMode mode = 9 [default = kKNShowModeNormal];\n  optional double autoplay_transition_delay = 10 [default = 5];\n  optional double autoplay_build_delay = 11 [default = 2];\n  optional bool idle_timer_active = 15;\n  optional double idle_timer_delay = 16 [default = 900];\n  optional .TSP.Reference soundtrack = 17;\n  optional bool automatically_plays_upon_open = 18;\n  optional .TSP.Reference slideList = 19;\n}";
    const PROJECTION_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const PROJECTION_SIZE: &str =
        "message Size {\n  required float width = 1;\n  required float height = 2;\n}";
    const PROJECTION_SHOW: &str = "message KeynoteShowArchive {\n  optional .LitchiIwaProjection.Reference ui_state = 1;\n  required .LitchiIwaProjection.Reference theme = 2;\n  required .LitchiIwaProjection.Size size = 4;\n  required .LitchiIwaProjection.Reference stylesheet = 5;\n  optional bool slide_numbers_visible = 6;\n  optional .LitchiIwaProjection.Reference recording = 7;\n  optional bool loop_presentation = 8;\n  optional int32 mode = 9 [default = 0];\n  optional double autoplay_transition_delay = 10 [default = 5];\n  optional double autoplay_build_delay = 11 [default = 2];\n  optional bool idle_timer_active = 15;\n  optional double idle_timer_delay = 16 [default = 900];\n  optional .LitchiIwaProjection.Reference soundtrack = 17;\n  optional bool automatically_plays_upon_open = 18;\n  optional .LitchiIwaProjection.Reference slide_list = 19;\n}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_keynote_show_generated {",
        "\"/buffa-keynote-show/iwa_keynote_show_buffa_protos.rs\"",
    ];

    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let keynote = fs::read_to_string(proto_directory.join("KNArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("KNShowArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let expected_projection_schema = [
        "syntax = \"proto2\";",
        "package LitchiIwaProjection;",
        PROJECTION_REFERENCE,
        PROJECTION_SIZE,
        PROJECTION_SHOW,
    ]
    .join("\n")
    .lines()
    .map(str::trim)
    .collect::<Vec<_>>()
    .join("\n");
    let lib = fs::read_to_string("src/lib.rs")?;
    if tsp.matches(TSP_REFERENCE).count() != 1
        || tsp.matches(TSP_SIZE).count() != 1
        || keynote.matches(KN_SLIDE_TREE).count() != 1
        || keynote.matches(KN_SHOW).count() != 1
        || projection.matches(PROJECTION_REFERENCE).count() != 1
        || projection.matches(PROJECTION_SIZE).count() != 1
        || projection.matches(PROJECTION_SHOW).count() != 1
        || projection_schema != expected_projection_schema
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
    {
        return Err(
            "derived Keynote show projection drifted from canonical fields, exceeded its 2 KiB source budget, or introduced generated repeated storage"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_theme_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const CANONICAL_FIELDS: [&str; 8] = [
        "required .TSS.ThemeArchive super = 1;",
        "repeated .TSP.Reference templates = 2;",
        "optional string uuid = 3;",
        "optional .TSP.Reference default_template_slide_node = 5;",
        "optional .TSP.Reference default_template_slide_node_reference = 6;",
        "optional bool default_template_slide_node_is_our_best_guess = 7;",
        "optional .TSP.Reference live_video_source_collection = 9;",
        "repeated .TSP.Reference motion_background_style_presets = 10;",
    ];
    const REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const PROJECTION: &str = "message KeynoteThemeArchive {\n  required bytes super = 1;\n  optional string uuid = 3;\n  optional Reference default_template_slide_node = 5;\n  optional Reference default_template_slide_node_reference = 6;\n  optional bool default_template_slide_node_is_our_best_guess = 7;\n  optional Reference live_video_source_collection = 9;\n}";

    let keynote = fs::read_to_string(proto_directory.join("KNArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("KNThemeArchiveProjection.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    if !CANONICAL_FIELDS
        .iter()
        .all(|declaration| keynote.matches(declaration).count() == 1)
        || projection.matches(REFERENCE).count() != 1
        || projection.matches(PROJECTION).count() != 1
        || !lib.contains("#[doc(hidden)]\npub mod buffa_keynote_theme_generated {")
        || !lib.contains("/buffa-keynote-theme/iwa_keynote_theme_buffa_protos.rs")
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
    {
        return Err(
            "derived Keynote theme projection drifted from KN.ThemeArchive or introduced generated repeated storage"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_theme_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const CANONICAL_FIELDS: [&str; 7] = [
        "optional .TSP.Reference legacy_stylesheet = 1;",
        "optional string theme_identifier = 3;",
        "optional .TSP.Reference document_stylesheet = 4;",
        "repeated .TSP.UUID old_uuids_for_preset_replacements = 5;",
        "repeated .TSP.UUID new_uuids_for_preset_replacements = 6;",
        "repeated .TSP.Color color_presets = 10;",
        "extensions 100 to 536870911;",
    ];
    const REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const COLOR: &str = "message Color {";
    const WRAPPER: &str = "message ThemeWrapper {\n  required bytes super = 1;\n}";
    const PROJECTION: &str = "message ThemeArchive {\n  optional bytes legacy_stylesheet = 1;\n  optional string theme_identifier = 3;\n  optional bytes document_stylesheet = 4;\n  optional bytes drawing_presets = 100;\n  optional bytes text_presets = 110;\n  optional bytes chart_presets = 120;\n  optional bytes table_presets = 200;\n  optional bytes application_presets = 210;\n}";

    let tss = fs::read_to_string(proto_directory.join("TSSArchives.proto"))?;
    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSSThemeArchiveProjection.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    if !CANONICAL_FIELDS
        .iter()
        .all(|declaration| tss.matches(declaration).count() == 1)
        || tsp.matches(REFERENCE).count() != 1
        || tsp.matches(COLOR).count() != 1
        || projection.matches(WRAPPER).count() != 1
        || projection.matches(PROJECTION).count() != 1
        || !lib.contains("mod buffa_theme_archive_generated {")
        || !lib.contains("/buffa-theme-archive/iwa_theme_archive_buffa_protos.rs")
        || projection.len() > 2 * 1024
        || projection
            .lines()
            .any(|line| line.trim_start().starts_with("repeated "))
    {
        return Err(
            "derived shared theme projection/codec drifted from TSS.ThemeArchive/TSP scalar schemas, introduced generated repeated storage, or added generated production encoding"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_placeholder_text_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const TSD_DRAWABLE: &str = "message DrawableArchive {";
    const TSD_SHAPE_SUPER: &str = "required .TSD.DrawableArchive super = 1;";
    const TSWP_SHAPE_INFO_FIELDS: [&str; 2] = [
        "required .TSD.ShapeArchive super = 1;",
        "optional .TSP.Reference owned_storage = 4;",
    ];
    const KN_PLACEHOLDER_FIELDS: [&str; 2] = [
        "required .TSWP.ShapeInfoArchive super = 1;",
        "optional .KN.PlaceholderArchive.Kind kind = 2 [default = kKindPlaceholder];",
    ];
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message Reference {\n\
required uint64 identifier = 1;\n\
optional int32 deprecated_type = 2;\n\
optional bool deprecated_is_external = 3;\n\
}\n\
message DrawableArchive {}\n\
message ShapeArchive {\n\
required .LitchiIwaProjection.DrawableArchive super = 1;\n\
}\n\
message ShapeInfoArchive {\n\
required .LitchiIwaProjection.ShapeArchive super = 1;\n\
optional .LitchiIwaProjection.Reference owned_storage = 4;\n\
}\n\
message PlaceholderArchive {\n\
required .LitchiIwaProjection.ShapeInfoArchive super = 1;\n\
optional int32 kind = 2 [default = 0];\n\
}";

    let reference_schema = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let drawable_schema = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let shape_info_schema = fs::read_to_string(proto_directory.join("TSWPArchives.proto"))?;
    let keynote_schema = fs::read_to_string(proto_directory.join("KNArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("KNPlaceholderTextOwnerArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let shape_block = drawable_schema
        .split_once("message ShapeArchive {")
        .and_then(|(_prefix, remainder)| {
            remainder.split_once("\n}\n\nmessage ConnectionLineArchive")
        })
        .map_or("", |(block, _suffix)| block);
    if reference_schema.matches(TSP_REFERENCE).count() != 1
        || drawable_schema.matches(TSD_DRAWABLE).count() != 1
        || shape_block.matches(TSD_SHAPE_SUPER).count() != 1
        || !TSWP_SHAPE_INFO_FIELDS
            .iter()
            .all(|declaration| shape_info_schema.matches(declaration).count() == 1)
        || !KN_PLACEHOLDER_FIELDS
            .iter()
            .all(|declaration| keynote_schema.matches(declaration).count() == 1)
        || projection_schema != PROJECTION_SCHEMA
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
    {
        return Err(
            "derived Keynote placeholder-text projection drifted from the canonical KN/TSWP/TSD/TSP owner chain, exceeded its 2 KiB source budget, or introduced generated repeated storage"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_speaker_notes_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const KN_TRANSITION: &str = "message TransitionArchive {\n  required .KN.TransitionAttributesArchive attributes = 2;\n}";
    const KN_NOTE: &str =
        "message NoteArchive {\n  required .TSP.Reference containedStorage = 1;\n}";
    const KN_SLIDE_FIELDS: [&str; 8] = [
        "required .TSP.Reference style = 1;",
        "required .KN.TransitionArchive transition = 4;",
        "optional .TSP.Reference titlePlaceholder = 5;",
        "optional .TSP.Reference bodyPlaceholder = 6;",
        "optional string name = 10;",
        "required bool inDocument = 19;",
        "optional .TSP.Reference slideNumberPlaceholder = 20;",
        "optional .TSP.Reference note = 27;",
    ];
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message Reference {\n\
required uint64 identifier = 1;\n\
optional int32 deprecated_type = 2;\n\
optional bool deprecated_is_external = 3;\n\
}\n\
message TransitionAttributesArchive {}\n\
message TransitionArchive {\n\
required .LitchiIwaProjection.TransitionAttributesArchive attributes = 2;\n\
}\n\
message SlideArchive {\n\
required .LitchiIwaProjection.Reference style = 1;\n\
required .LitchiIwaProjection.TransitionArchive transition = 4;\n\
optional .LitchiIwaProjection.Reference title_placeholder = 5;\n\
optional .LitchiIwaProjection.Reference body_placeholder = 6;\n\
optional string name = 10;\n\
required bool in_document = 19;\n\
optional .LitchiIwaProjection.Reference slide_number_placeholder = 20;\n\
optional .LitchiIwaProjection.Reference note = 27;\n\
}\n\
message NoteArchive {\n\
required .LitchiIwaProjection.Reference contained_storage = 1;\n\
}";

    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let keynote = fs::read_to_string(proto_directory.join("KNArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("KNSpeakerNotesArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let slide_block = keynote
        .split_once("message SlideArchive {")
        .and_then(|(_prefix, remainder)| remainder.split_once("\n}\n\nmessage SlideNodeArchive"))
        .map_or("", |(block, _suffix)| block);
    if tsp.matches(TSP_REFERENCE).count() != 1
        || keynote.matches(KN_TRANSITION).count() != 1
        || keynote.matches(KN_NOTE).count() != 1
        || !KN_SLIDE_FIELDS
            .iter()
            .all(|declaration| slide_block.matches(declaration).count() == 1)
        || projection_schema != PROJECTION_SCHEMA
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
    {
        return Err(
            "derived Keynote speaker-notes projection drifted from TSP.Reference or the selected KN owner fields, exceeded its 2 KiB source budget, or introduced generated repeated storage"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_slide_drawables_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const KN_TRANSITION: &str = "message TransitionArchive {\n  required .KN.TransitionAttributesArchive attributes = 2;\n}";
    const KN_SLIDE_FIELDS: [&str; 5] = [
        "required .TSP.Reference style = 1;",
        "required .KN.TransitionArchive transition = 4;",
        "repeated .TSP.Reference owned_drawables = 7;",
        "repeated .TSP.Reference drawables_z_order = 42;",
        "required bool inDocument = 19;",
    ];
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message Reference {\n\
required uint64 identifier = 1;\n\
optional int32 deprecated_type = 2;\n\
optional bool deprecated_is_external = 3;\n\
}\n\
message TransitionAttributesArchive {}\n\
message TransitionArchive {\n\
required .LitchiIwaProjection.TransitionAttributesArchive attributes = 2;\n\
}\n\
message SlideArchive {\n\
required .LitchiIwaProjection.Reference style = 1;\n\
required .LitchiIwaProjection.TransitionArchive transition = 4;\n\
repeated .LitchiIwaProjection.Reference owned_drawables = 7;\n\
required bool in_document = 19;\n\
repeated .LitchiIwaProjection.Reference drawables_z_order = 42;\n\
}";

    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let keynote = fs::read_to_string(proto_directory.join("KNArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("KNSlideDrawableOrderArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let slide_block = keynote
        .split_once("message SlideArchive {")
        .and_then(|(_prefix, remainder)| remainder.split_once("\n}\n\nmessage SlideNodeArchive"))
        .map_or("", |(block, _suffix)| block);
    if tsp.matches(TSP_REFERENCE).count() != 1
        || keynote.matches(KN_TRANSITION).count() != 1
        || !KN_SLIDE_FIELDS
            .iter()
            .all(|declaration| slide_block.matches(declaration).count() == 1)
        || projection_schema != PROJECTION_SCHEMA
        || projection.len() > 2 * 1024
        || projection_schema.matches("repeated ").count() != 2
    {
        return Err(
            "derived Keynote slide-drawable projection drifted from canonical KN/TSP fields or exceeded its 2 KiB source budget"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_slide_number_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const NODE: &str = "optional bool isSlideNumberVisible = 18 [default = false];";
    const STORAGE: [&str; 4] = [
        "optional .TSWP.StorageArchive.KindType kind = 1 [default = TEXTBOX];",
        "repeated string text = 3;",
        "optional .TSWP.ObjectAttributeTable table_attachment = 9;",
        "optional bool in_document = 10 [default = false];",
    ];
    const TEXTUAL: [&str; 2] = [
        "optional string string_equivalent = 1;",
        "optional .TSWP.TextualAttachmentArchive.Kind kind = 2;",
    ];
    const ATTACHMENT: &str = "required .TSWP.TextualAttachmentArchive super = 1;";
    const TABLE: &str = "repeated .TSWP.ObjectAttributeTable.ObjectAttribute entries = 1;";
    const ENTRY: [&str; 2] = [
        "required uint32 character_index = 1;",
        "optional .TSP.Reference object = 2;",
    ];
    const PROJECTION: &str = "syntax = \"proto2\";\npackage LitchiIwaProjection;\nmessage SlideNumberNodeArchive {\noptional bool is_slide_number_visible = 18 [default = false];\n}\nmessage SlideNumberStorageArchive {\noptional int32 kind = 1 [default = 3];\noptional bytes attachment_table = 9;\noptional bool in_document = 10 [default = false];\n}\nmessage TextualAttachmentArchive {\noptional string string_equivalent = 1;\noptional int32 kind = 2;\n}\nmessage SlideNumberAttachmentArchive {\nrequired .LitchiIwaProjection.TextualAttachmentArchive super = 1;\n}";
    let keynote = fs::read_to_string(proto_directory.join("KNArchives.proto"))?;
    let text = fs::read_to_string(proto_directory.join("TSWPArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("KNSlideNumberArchive.proto"))?;
    let normalized = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    if keynote.matches(NODE).count() != 1
        || !STORAGE.iter().all(|field| text.matches(field).count() == 1)
        || !TEXTUAL.iter().all(|field| text.matches(field).count() == 1)
        || keynote.matches(ATTACHMENT).count() != 1
        || text.matches(TABLE).count() != 1
        || !ENTRY.iter().all(|field| text.contains(field))
        || normalized != PROJECTION
        || projection.len() > 2 * 1024
        || !fs::read_to_string("src/lib.rs")?
            .contains("#[doc(hidden)]\npub mod buffa_keynote_slide_number_generated")
    {
        return Err("derived Keynote slide-number projection drifted from the selected KN/TSWP fields, introduced generated repeated storage, or lost its hidden generated boundary".into());
    }
    Ok(())
}

pub(super) fn enforce_keynote_soundtrack_settings_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const SHOW: &str = "optional .TSP.Reference soundtrack = 17;";
    const SOUNDTRACK: [&str; 3] = [
        "optional double volume = 1;",
        "optional .KN.Soundtrack.SoundtrackMode mode = 2 [default = kKNSoundtrackModePlayOnce];",
        "repeated .TSP.DataReference movie_media = 3;",
    ];
    let keynote = fs::read_to_string(proto_directory.join("KNArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("KNSoundtrackSettingsArchive.proto"))?;
    if keynote.matches(SHOW).count() != 1
        || !SOUNDTRACK
            .iter()
            .all(|field| keynote.matches(field).count() == 1)
        || projection.contains("repeated ")
        || projection.len() > 2 * 1024
        || !fs::read_to_string("src/lib.rs")?
            .contains("#[doc(hidden)]\npub mod buffa_keynote_soundtrack_settings_generated")
    {
        return Err("derived Keynote soundtrack-settings projection drifted from Show/Soundtrack scalar routes, introduced generated repeated storage, or lost its hidden boundary".into());
    }
    Ok(())
}

pub(super) fn enforce_keynote_slide_transition_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const CANONICAL_SLIDE: &str = "required .KN.TransitionArchive transition = 4;";
    const CANONICAL_TRANSITION: &str = "required .KN.TransitionAttributesArchive attributes = 2;";
    const CANONICAL_ANIMATION: [&str; 16] = [
        "optional string animation_type = 1;",
        "optional string effect = 2;",
        "optional double duration = 3;",
        "optional uint32 direction = 4;",
        "optional double delay = 5;",
        "optional bool is_automatic = 6;",
        "optional .TSP.Color color = 7;",
        "optional .TSD.PathSourceArchive custom_effect_timing_curve_1 = 8;",
        "optional .TSD.PathSourceArchive custom_effect_timing_curve_2 = 9;",
        "optional .TSD.PathSourceArchive custom_effect_timing_curve_3 = 10;",
        "optional uint32 random_number_seed = 11;",
        "optional double custom_detail = 12;",
        "optional string custom_effect_timing_curve_theme_name_1 = 13;",
        "optional string custom_effect_timing_curve_theme_name_2 = 14;",
        "optional string custom_effect_timing_curve_theme_name_3 = 15;",
        "optional bool writing_direction_is_rtl = 16;",
    ];
    const CANONICAL_ATTRIBUTES: [&str; 10] = [
        "optional .KN.AnimationAttributesArchive animationAttributes = 8;",
        "optional float custom_twist = 9;",
        "optional uint32 custom_mosaic_size = 10;",
        "optional uint32 custom_mosaic_type = 11;",
        "optional bool custom_bounce = 12;",
        "optional bool custom_magic_move_fade_unmatched_objects = 13;",
        "optional .KN.TransitionAttributesArchive.TransitionCustomAttributesTimingCurveType custom_timing_curve = 15;",
        "optional .KN.TransitionAttributesArchive.TransitionCustomAttributesTextDeliveryType custom_text_delivery_type = 16;",
        "optional bool custom_motion_blur = 17;",
        "optional float custom_travel_distance = 18;",
    ];
    const CANONICAL_SLIDE_NODE: &str = "required bool hasTransition = 7;";
    const PROJECTION_MESSAGES: [&str; 5] = [
        "message KeynoteAnimationAttributes {",
        "message KeynoteTransitionAttributes {",
        "message KeynoteTransitionArchive {",
        "message KeynoteSlideTransitionArchive {",
        "message KeynoteSlideNodeTransitionArchive {",
    ];
    const PROJECTION_FIELDS: [&str; 29] = [
        "optional string animation_type = 1;",
        "optional string effect = 2;",
        "optional double duration = 3;",
        "optional uint32 direction = 4;",
        "optional double delay = 5;",
        "optional bool is_automatic = 6;",
        "optional bytes color = 7;",
        "optional bytes custom_effect_timing_curve_1 = 8;",
        "optional bytes custom_effect_timing_curve_2 = 9;",
        "optional bytes custom_effect_timing_curve_3 = 10;",
        "optional uint32 random_number_seed = 11;",
        "optional double custom_detail = 12;",
        "optional string custom_effect_timing_curve_theme_name_1 = 13;",
        "optional string custom_effect_timing_curve_theme_name_2 = 14;",
        "optional string custom_effect_timing_curve_theme_name_3 = 15;",
        "optional bool writing_direction_is_rtl = 16;",
        "optional .LitchiIwaProjection.KeynoteAnimationAttributes animation_attributes = 8;",
        "optional float custom_twist = 9;",
        "optional uint32 custom_mosaic_size = 10;",
        "optional uint32 custom_mosaic_type = 11;",
        "optional bool custom_bounce = 12;",
        "optional bool custom_magic_move_fade_unmatched_objects = 13;",
        "optional int32 custom_timing_curve = 15;",
        "optional int32 custom_text_delivery_type = 16;",
        "optional bool custom_motion_blur = 17;",
        "optional float custom_travel_distance = 18;",
        "required .LitchiIwaProjection.KeynoteTransitionAttributes attributes = 2;",
        "required .LitchiIwaProjection.KeynoteTransitionArchive transition = 4;",
        "required bool has_transition = 7;",
    ];

    let keynote = fs::read_to_string(proto_directory.join("KNArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("KNSlideTransitionArchive.proto"))?;
    let animation_block = keynote
        .split_once("message AnimationAttributesArchive {")
        .and_then(|(_prefix, remainder)| {
            remainder.split_once("\n}\n\nmessage TransitionAttributesArchive")
        })
        .map_or("", |(block, _suffix)| block);
    let attributes_block = keynote
        .split_once("message TransitionAttributesArchive {")
        .and_then(|(_prefix, remainder)| remainder.split_once("\n}\n\nmessage TransitionArchive"))
        .map_or("", |(block, _suffix)| block);
    if keynote.matches(CANONICAL_SLIDE).count() != 1
        || keynote.matches(CANONICAL_TRANSITION).count() != 1
        || !CANONICAL_ANIMATION
            .iter()
            .all(|declaration| animation_block.matches(declaration).count() == 1)
        || !CANONICAL_ATTRIBUTES
            .iter()
            .all(|declaration| attributes_block.matches(declaration).count() == 1)
        || keynote.matches(CANONICAL_SLIDE_NODE).count() != 1
        || !PROJECTION_MESSAGES
            .iter()
            .all(|declaration| projection.matches(declaration).count() == 1)
        || !PROJECTION_FIELDS
            .iter()
            .all(|declaration| projection.matches(declaration).count() == 1)
        || projection.len() > 4 * 1024
        || projection.contains("repeated ")
    {
        return Err(
            "derived Keynote slide-transition projection drifted from canonical KN fields, exceeded its 4 KiB source budget, or introduced generated repeated storage"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_slide_background_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const FILL_FIELDS: [&str; 3] = [
        "optional .TSP.Color color = 1;",
        "optional .TSD.GradientArchive gradient = 2;",
        "optional .TSD.ImageFillArchive image = 3;",
    ];
    const COLOR_FIELDS: [&str; 11] = [
        "required .TSP.Color.ColorModel model = 1;",
        "optional float r = 3;",
        "optional float g = 4;",
        "optional float b = 5;",
        "optional float a = 6 [default = 1];",
        "optional float c = 7;",
        "optional float m = 8;",
        "optional float y = 9;",
        "optional float k = 10;",
        "optional float w = 11;",
        "optional .TSP.Color.RGBColorSpace rgbspace = 12;",
    ];
    const GRADIENT_FIELDS: [&str; 6] = [
        "optional .TSD.GradientArchive.GradientType type = 1;",
        "repeated .TSD.GradientArchive.GradientStop stops = 2;",
        "optional float opacity = 3;",
        "optional bool advancedGradient = 4;",
        "optional .TSD.AngleGradientArchive anglegradient = 5;",
        "optional .TSD.TransformGradientArchive transformgradient = 6;",
    ];
    const IMAGE_FIELDS: [&str; 9] = [
        "optional .TSP.DataReference imagedata = 6;",
        "optional .TSD.ImageFillArchive.ImageFillTechnique technique = 2 [default = NaturalSize];",
        "optional .TSP.Color tint = 3;",
        "optional .TSP.Size fillsize = 4;",
        "optional .TSP.DataReference originalimagedata = 7 [deprecated = true];",
        "optional bool interpretsUntaggedImageDataAsGeneric = 8;",
        "optional .TSP.Color referencecolor = 9;",
        "optional .TSP.Reference database_imagedata = 1;",
        "optional .TSP.Reference database_originalimagedata = 5;",
    ];
    const PROJECTION_FIELDS: [&str; 14] = [
        "optional KeynoteColorArchive color = 1;",
        "optional bytes gradient = 2;",
        "optional bytes image = 3;",
        "required int32 model = 1;",
        "optional float r = 3;",
        "optional float g = 4;",
        "optional float b = 5;",
        "optional float a = 6;",
        "optional float c = 7;",
        "optional float m = 8;",
        "optional float y = 9;",
        "optional float k = 10;",
        "optional float w = 11;",
        "optional int32 rgbspace = 12;",
    ];

    let drawing = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let common = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("KNSlideBackgroundArchive.proto"))?;
    let fill_block = proto_message_block(&drawing, "FillArchive").unwrap_or("");
    let gradient_block = proto_message_block(&drawing, "GradientArchive").unwrap_or("");
    let image_block = proto_message_block(&drawing, "ImageFillArchive").unwrap_or("");
    let color_block = proto_message_block(&common, "Color").unwrap_or("");
    let fill_ok = FILL_FIELDS
        .iter()
        .all(|field| fill_block.matches(field).count() == 1);
    let color_ok = COLOR_FIELDS
        .iter()
        .all(|field| color_block.matches(field).count() == 1);
    let gradient_ok = GRADIENT_FIELDS
        .iter()
        .all(|field| gradient_block.matches(field).count() == 1);
    let image_ok = IMAGE_FIELDS
        .iter()
        .all(|field| image_block.matches(field).count() == 1);
    let projection_ok = PROJECTION_FIELDS
        .iter()
        .all(|field| projection.matches(field).count() == 1);
    let forbidden_ok = projection.len() <= 2 * 1024 && !projection.contains("repeated ");
    if !(fill_ok && color_ok && gradient_ok && image_ok && projection_ok && forbidden_ok) {
        return Err(format!(
            "derived Keynote slide-background projection drift: fill={fill_ok} color={color_ok} gradient={gradient_ok} image={image_ok} projection={projection_ok} forbidden={forbidden_ok} repeated={} (fill block {} bytes, color {} bytes, gradient {} bytes, image {} bytes, projection {} bytes)",
            projection.contains("repeated "),
            fill_block.len(), color_block.len(), gradient_block.len(), image_block.len(), projection.len()
        ).into());
    }
    Ok(())
}
