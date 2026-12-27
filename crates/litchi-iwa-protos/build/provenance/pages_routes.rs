use std::{error::Error, fs, path::Path};

use super::super::lexed_source::rust_code_marker_count;
use super::proto::{proto_field, proto_message_block};
use super::rust::rust_non_public_declaration_count;

pub(super) fn enforce_pages_native_message_provenance(
    proto_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    // Native IWA object type numbers are not part of the protobuf schemas.
    // Keep their workspace routes private and check them only as a build-time
    // provenance seam. The canonical message blocks below are the authority
    // for what each number means; no ID is added to the public codec API.
    const ROUTE_DECLARATIONS: [(&str, &str, &str, &str); 9] = [
        (
            "../litchi-pages/src/package.rs",
            "const SECTION_MESSAGE_TYPE: u32 = 10_011;",
            "../litchi-pages/src/package.rs",
            "unique_message_payload(&object.messages, SECTION_MESSAGE_TYPE",
        ),
        (
            "../litchi-pages/src/package.rs",
            "const FOOTNOTE_REFERENCE_MESSAGE_TYPE: u32 = 2_008;",
            "../litchi-pages/src/package.rs",
            "FOOTNOTE_REFERENCE_MESSAGE_TYPE,\n        &format!(\"Pages footnote reference object",
        ),
        (
            "../litchi-pages/src/package.rs",
            "const TEXTUAL_ATTACHMENT_MESSAGE_TYPE: u32 = 2_004;",
            "../litchi-pages/src/package.rs",
            "TEXTUAL_ATTACHMENT_MESSAGE_TYPE,\n        &format!(\"Pages footnote marker object",
        ),
        (
            "../litchi-pages/src/package/document_settings.rs",
            "const DOCUMENT_MESSAGE_TYPE: u32 = 10_000;",
            "../litchi-pages/src/package/document_settings.rs",
            "page_layout::unique_message(root, DOCUMENT_MESSAGE_TYPE)",
        ),
        (
            "../litchi-pages/src/package/document_settings.rs",
            "const SETTINGS_MESSAGE_TYPE: u32 = 10_012;",
            "../litchi-pages/src/package/document_settings.rs",
            "RawMessage {\n                    type_: SETTINGS_MESSAGE_TYPE,",
        ),
        (
            "../litchi-pages/src/package/page_layout.rs",
            "const DOCUMENT_MESSAGE_TYPE: u32 = 10_000;",
            "../litchi-pages/src/package/page_layout.rs",
            "unique_message(document_object, DOCUMENT_MESSAGE_TYPE)?",
        ),
        (
            "../litchi-pages/src/package/section_transaction.rs",
            "pub(super) const TEMPLATE_MESSAGE_TYPE: u32 = 10_143;",
            "../litchi-pages/src/package/section_settings.rs",
            "transaction::unique_message(object, transaction::TEMPLATE_MESSAGE_TYPE, path)?",
        ),
        (
            "../litchi-pages/src/package/section_transaction.rs",
            "pub(super) const STORAGE_MESSAGE_TYPES: [u32; 2] = [2_001, 2_022];",
            "../litchi-pages/src/package/section_transaction.rs",
            "STORAGE_MESSAGE_TYPES.contains(&message.type_)",
        ),
        (
            "../litchi-pages/src/package/table_lock.rs",
            "const ROOT_MESSAGE_TYPE: u32 = 10_000;",
            "../litchi-pages/src/package/table_lock.rs",
            "ROOT_MESSAGE_TYPE,\n        budget,",
        ),
    ];
    // Keep the additional live consumers tied to their exact production
    // decode/remap/write sites. The declaration table above proves that the
    // private numeric routes exist; these markers prove that each route is
    // still used by the intended code path rather than a comment, string, or
    // test-only compatibility shim.
    const PRODUCTION_ROUTE_MARKERS: [(&str, &str, usize); 17] = [
        (
            "../litchi-pages/src/package.rs",
            "let payload = unique_message_payload(&object.messages, 10_000, \"Pages root object 1\")?",
            1,
        ),
        (
            "../litchi-pages/src/package/footnote_text.rs",
            "let root = root_references_with_limits(components, package.state.source.limits())",
            1,
        ),
        (
            "../litchi-pages/src/package/footnote_text.rs",
            "let payload = unique_message_payload(\n            &reference.messages,\n            FOOTNOTE_REFERENCE_MESSAGE_TYPE,",
            1,
        ),
        (
            "../litchi-pages/src/package/footnote_text.rs",
            "let marker_payload = unique_message_payload(\n            &marker.messages,\n            TEXTUAL_ATTACHMENT_MESSAGE_TYPE,",
            1,
        ),
        (
            "../litchi-pages/src/package/section_pagination.rs",
            ".filter(|(_index, message)| message.type_ == SECTION_MESSAGE_TYPE)",
            1,
        ),
        (
            "../litchi-pages/src/package/section_pagination.rs",
            "type_: SECTION_MESSAGE_TYPE,\n                data: rewritten,",
            1,
        ),
        (
            "../litchi-pages/src/package/section_pagination.rs",
            ".filter(|message| message.type_ == SECTION_MESSAGE_TYPE)",
            1,
        ),
        (
            "../litchi-pages/src/package/section_settings.rs",
            "transaction::resolve_target(package, position, budget)?",
            1,
        ),
        (
            "../litchi-pages/src/package/section_settings.rs",
            "transaction::unique_message(object, transaction::TEMPLATE_MESSAGE_TYPE, path)?",
            1,
        ),
        (
            "../litchi-pages/src/package/section_settings.rs",
            "transaction::STORAGE_MESSAGE_TYPES.contains(&message.type_)",
            1,
        ),
        (
            "../litchi-pages/src/package/section_background.rs",
            "transaction::resolve_target(source, position, &mut budget).map_err(map_transaction)?",
            1,
        ),
        (
            "../litchi-pages/src/package/section_background.rs",
            "transaction::resolve_target(package, position, budget).map_err(map_transaction)?",
            1,
        ),
        (
            "../litchi-pages/src/package/section_text.rs",
            "transaction::resolve_body_target(source, position, &mut budget)",
            1,
        ),
        (
            "../litchi-pages/src/package/footnote_text.rs",
            "let body = find_object(components, body_identifier.get())",
            1,
        ),
        (
            "../litchi-pages/src/package/footnote_text.rs",
            ".object_mut(native_footnote.reference_identifier.get())",
            1,
        ),
        (
            "../litchi-pages/src/package/footnote_text.rs",
            ".object_mut(native_footnote.storage_identifier.get())",
            1,
        ),
        (
            "../litchi-pages/src/package/footnote_text.rs",
            "let marker_identifier = footnote_marker_identifier(",
            1,
        ),
    ];
    const MOVIE_FIELDS: [&str; 2] = [
        "required .TSD.DrawableArchive super = 1;",
        "optional bool audioOnly = 9;",
    ];
    const CAPTION_FIELDS: [&str; 3] = [
        "required .TSWP.ShapeInfoArchive super = 1;",
        "optional .TSP.Reference placement = 2;",
        "optional .TSD.CaptionOrTitleKind childInfoKind = 3;",
    ];
    const FOOTNOTE_FIELDS: [&str; 3] = [
        "optional .TSWP.TextualAttachmentArchive super = 1;",
        "optional .TSP.Reference contained_storage = 2;",
        "optional string custom_mark_string = 3;",
    ];
    const TEXTUAL_FIELDS: [&str; 2] = [
        "optional string string_equivalent = 1;",
        "optional .TSWP.TextualAttachmentArchive.Kind kind = 2;",
    ];
    const DOCUMENT_FIELDS: [&str; 17] = [
        "required .TSA.DocumentArchive super = 15;",
        "optional .TSP.Reference body_storage = 4;",
        "optional .TSP.Reference section = 5;",
        "optional .TSP.Reference settings = 7;",
        "optional .TSP.Reference deprecated_layout_state = 11;",
        "optional .TSP.Reference deprecated_view_state = 12;",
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
    const SETTINGS_FIELDS: [&str; 10] = [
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
    const SECTION_FIELDS: [&str; 12] = [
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

    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let tsa = fs::read_to_string(proto_directory.join("TSAArchives.proto"))?;
    let tswp = fs::read_to_string(proto_directory.join("TSWPArchives.proto"))?;
    let tp = fs::read_to_string(proto_directory.join("TPArchives.proto"))?;
    let Some(movie) = proto_message_block(&tsd, "MovieArchive") else {
        return Err("Pages native-ID provenance lost TSD.MovieArchive".into());
    };
    let Some(caption) = proto_message_block(&tsa, "CaptionInfoArchive") else {
        return Err("Pages native-ID provenance lost TSA.CaptionInfoArchive".into());
    };
    let Some(footnote) = proto_message_block(&tswp, "FootnoteReferenceAttachmentArchive") else {
        return Err(
            "Pages native-ID provenance lost TSWP.FootnoteReferenceAttachmentArchive".into(),
        );
    };
    let Some(textual) = proto_message_block(&tswp, "TextualAttachmentArchive") else {
        return Err("Pages native-ID provenance lost TSWP.TextualAttachmentArchive".into());
    };
    let Some(document) = proto_message_block(&tp, "DocumentArchive") else {
        return Err("Pages native-ID provenance lost TP.DocumentArchive".into());
    };
    let Some(settings) = proto_message_block(&tp, "SettingsArchive") else {
        return Err("Pages native-ID provenance lost TP.SettingsArchive".into());
    };
    let Some(section) = proto_message_block(&tp, "SectionArchive") else {
        return Err("Pages native-ID provenance lost TP.SectionArchive".into());
    };

    let canonical_scope_ok = MOVIE_FIELDS
        .iter()
        .all(|field| proto_field(movie, field) == 1)
        && CAPTION_FIELDS
            .iter()
            .all(|field| proto_field(caption, field) == 1)
        && FOOTNOTE_FIELDS
            .iter()
            .all(|field| proto_field(footnote, field) == 1)
        && TEXTUAL_FIELDS
            .iter()
            .all(|field| proto_field(textual, field) == 1)
        && DOCUMENT_FIELDS
            .iter()
            .all(|field| proto_field(document, field) == 1)
        && SETTINGS_FIELDS
            .iter()
            .all(|field| proto_field(settings, field) == 1)
        && SECTION_FIELDS
            .iter()
            .all(|field| proto_field(section, field) == 1);

    // A standalone publication of litchi-iwa-protos has no sibling editor
    // sources. In that layout the schema-side guard still runs, while the
    // workspace-only numeric route check is intentionally skipped. A partial
    // sibling checkout is an error so one missing route cannot weaken this
    // seam silently.
    const ADDITIONAL_ROUTE_SOURCES: [&str; 5] = [
        "../litchi-pages/src/package/footnote_text.rs",
        "../litchi-pages/src/package/section_background.rs",
        "../litchi-pages/src/package/section_pagination.rs",
        "../litchi-pages/src/package/section_settings.rs",
        "../litchi-pages/src/package/section_text.rs",
    ];
    let any_route_present = ROUTE_DECLARATIONS
        .iter()
        .any(|(declaration_path, _, use_path, _)| {
            Path::new(declaration_path).is_file() || Path::new(use_path).is_file()
        })
        || ADDITIONAL_ROUTE_SOURCES
            .iter()
            .any(|path| Path::new(path).is_file());
    let all_routes_present = ROUTE_DECLARATIONS
        .iter()
        .all(|(declaration_path, _, use_path, _)| {
            Path::new(declaration_path).is_file() && Path::new(use_path).is_file()
        })
        && ADDITIONAL_ROUTE_SOURCES
            .iter()
            .all(|path| Path::new(path).is_file());
    let route_scope_ok = if !any_route_present {
        true
    } else if !all_routes_present {
        false
    } else {
        let declarations_ok = ROUTE_DECLARATIONS
            .iter()
            .map(|(declaration_path, declaration, use_path, use_marker)| {
                fs::read_to_string(declaration_path).and_then(|declaration_source| {
                    fs::read_to_string(use_path).map(|use_source| {
                        rust_non_public_declaration_count(&declaration_source, declaration) == 1
                            && rust_code_marker_count(&use_source, use_marker) == 1
                    })
                })
            })
            .collect::<Result<Vec<_>, _>>()?
            .into_iter()
            .all(|matches| matches);
        let production_markers_ok = PRODUCTION_ROUTE_MARKERS
            .iter()
            .map(|(path, marker, expected_count)| {
                fs::read_to_string(path)
                    .map(|source| rust_code_marker_count(&source, marker) == *expected_count)
            })
            .collect::<Result<Vec<_>, _>>()?
            .into_iter()
            .all(|matches| matches);
        declarations_ok && production_markers_ok
    };

    if !canonical_scope_ok || !route_scope_ok {
        return Err(
            "Pages native message provenance drifted: Movie 3007 and Caption 633 schema fields, FootnoteReference 2008, TextualAttachment 2004, section template/storage (10143/2001/2022), package Document/Section/Settings (10000/10011/10012), or table-lock root (10000) routes no longer match their message-scoped canonical declarations and production decode/remap/write sites"
                .into(),
        );
    }
    Ok(())
}
