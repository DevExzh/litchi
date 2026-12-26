use std::{error::Error, fs, path::Path};

use sha2::{Digest, Sha256};

use super::proto::{proto_field, proto_message_block, sha256_hex};

pub(super) fn enforce_text_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TEXT_DECLARATION: &str = "repeated string text = 3;";
    // Pin the complete canonical StorageArchive declaration, not merely a
    // globally matching field spelling.  A duplicate `text = 3` in another
    // message must never authorize this ingress projection.
    const STORAGE_ARCHIVE_DIGEST: &str =
        "280fa513b7bda90cd2866d50ef250129afc885e7296fa391937dd93e9a143936";

    let canonical = fs::read_to_string(proto_directory.join("TSWPArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("TSWPStorageArchive.proto"))?;
    let Some(storage_archive) = proto_message_block(&canonical, "StorageArchive") else {
        return Err("TSWP text provenance lost the canonical StorageArchive message".into());
    };
    if proto_field(storage_archive, TEXT_DECLARATION) != 1
        || sha256_hex(storage_archive) != STORAGE_ARCHIVE_DIGEST
        || projection.matches(TEXT_DECLARATION).count() != 1
    {
        return Err(
            "derived TSWP text projection is out of sync with StorageArchive field 3".into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_comment_storage_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_PROJECTION_DIGEST: &str =
        "396d98fd78f6a417a57af4a1e7f3830362e3174753687aef2fe49aaf7a88087d";
    const TSD_FIELDS: [&str; 5] = [
        "optional string text = 1;",
        "optional .TSP.Date creation_date = 2;",
        "optional .TSP.Reference author = 3;",
        "repeated .TSP.Reference replies = 4;",
        "optional .TSP.UUID storage_uuid = 5;",
    ];
    const TSP_DATE: &str = "message Date {\n  required double seconds = 1;\n}";
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const TSP_UUID: &str =
        "message UUID {\n  required uint64 lower = 1;\n  required uint64 upper = 2;\n}";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaCommentStorageProjection;\n\
message Date {\n\
required double seconds = 1;\n\
}\n\
message Reference {\n\
required uint64 identifier = 1;\n\
optional int32 deprecated_type = 2;\n\
optional bool deprecated_is_external = 3;\n\
}\n\
message Uuid {\n\
required uint64 lower = 1;\n\
required uint64 upper = 2;\n\
}\n\
message CommentStorageArchive {\n\
optional string text = 1;\n\
optional .LitchiIwaCommentStorageProjection.Date creation_date = 2;\n\
optional .LitchiIwaCommentStorageProjection.Reference author = 3;\n\
optional .LitchiIwaCommentStorageProjection.Uuid storage_uuid = 5;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_comment_storage_generated {",
        "\"/buffa-numbers-comment-storage/iwa_comment_storage_buffa_protos.rs\"",
    ];

    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSDCommentStorageArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let projection_digest = Sha256::digest(projection.as_bytes())
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    let expected_projection_schema = PROJECTION_SCHEMA
        .lines()
        .map(str::trim)
        .collect::<Vec<_>>()
        .join("\n");
    let lib = fs::read_to_string("src/lib.rs")?;
    if !TSD_FIELDS
        .iter()
        .all(|declaration| tsd.matches(declaration).count() == 1)
        || tsp.matches(TSP_DATE).count() != 1
        || tsp.matches(TSP_REFERENCE).count() != 1
        || tsp.matches(TSP_UUID).count() != 1
        || projection_schema != expected_projection_schema
        || projection_digest != EXPECTED_PROJECTION_DIGEST
        || projection.len() > 3 * 1024
        || projection_schema.contains("repeated ")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived Numbers comment-storage projection drifted from canonical TSD/TSP fields, exposed repeated generated replies, or lost its hidden module"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_number_attachment_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const SOURCE_FIELDS: [&str; 4] = [
        "optional .TSWP.TextualAttachmentArchive super = 1;",
        "optional uint32 number_format = 2;",
        "optional string string_value = 3;",
        "optional string number_format_name = 4;",
    ];
    const TEXTUAL_FIELDS: [&str; 2] = [
        "optional string string_equivalent = 1;",
        "optional .TSWP.TextualAttachmentArchive.Kind kind = 2;",
    ];
    const PROJECTION: &str = "syntax = \"proto2\";\npackage LitchiIwaProjection;\nmessage TextualAttachmentArchive {\noptional string string_equivalent = 1;\noptional int32 kind = 2;\n}\nmessage NumberAttachmentArchive {\noptional .LitchiIwaProjection.TextualAttachmentArchive super = 1;\noptional uint32 number_format = 2;\noptional string string_value = 3;\noptional string number_format_name = 4;\n}";
    let source = fs::read_to_string(proto_directory.join("TSWPArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSWPNumberAttachmentArchive.proto"))?;
    let normalized = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let number = proto_message_block(&source, "NumberAttachmentArchive").unwrap_or_default();
    let textual = proto_message_block(&source, "TextualAttachmentArchive").unwrap_or_default();
    if !SOURCE_FIELDS
        .iter()
        .all(|field| proto_field(number, field) == 1)
        || !TEXTUAL_FIELDS
            .iter()
            .all(|field| proto_field(textual, field) == 1)
        || normalized != PROJECTION
        || projection.len() > 2 * 1024
    {
        return Err("number-attachment projection differs from TSWP or exceeds 2 KiB".into());
    }
    Ok(())
}
