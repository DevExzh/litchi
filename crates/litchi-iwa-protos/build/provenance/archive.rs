use std::{error::Error, fs, path::Path};

pub(super) fn enforce_package_metadata_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const CANONICAL: &[&str] = &[
        "message PackageMetadata {",
        "required uint64 last_object_identifier = 1;",
        "optional uint64 save_token = 8 [default = 0];",
        "repeated .TSP.ComponentInfo components = 3;",
        "repeated .TSP.ComponentInfo versioned_components = 11;",
        "message ComponentInfo {",
        "required uint64 identifier = 1;",
        "required string preferred_locator = 2;",
        "optional string locator = 3;",
        "optional uint64 save_token = 12 [default = 0];",
        "repeated .TSP.ComponentExternalReference external_references = 6;",
        "repeated .TSP.ComponentDataReference data_references = 7;",
        "repeated .TSP.ObjectUUIDMapEntry object_uuid_map_entries = 11;",
        "repeated .TSP.ComponentExternalReference versioned_external_references = 18;",
        "repeated uint64 ambiguous_object_identifiers = 20 [packed = true];",
        "message ComponentExternalReference {",
        "required uint64 component_identifier = 1;",
        "optional uint64 object_identifier = 2;",
        "optional bool is_weak = 3;",
        "message ComponentDataReference {",
        "message ObjectReference {",
        "required uint64 object_identifier = 1;",
        "required uint32 count = 2;",
        "required uint64 data_identifier = 1;",
        "repeated .TSP.ComponentDataReference.ObjectReference object_reference_list = 2;",
        "message ObjectUUIDMapEntry {",
        "required uint64 identifier = 1;",
        "required .TSP.UUID uuid = 2;",
        "message UUID {",
        "required uint64 lower = 1;",
        "required uint64 upper = 2;",
    ];
    let canonical = fs::read_to_string(proto_directory.join("TSPArchiveMessages.proto"))?;
    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSPPackageMetadataArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    const EXPECTED_PROJECTION_SCHEMA: &str = r#"syntax = "proto2";
package LitchiIwaPackageMetadataProjection;
message PackageMetadataArchive {
required uint64 last_object_identifier = 1;
optional uint64 save_token = 8;
}
message ComponentInfoArchive {
required uint64 identifier = 1;
required string preferred_locator = 2;
optional string locator = 3;
optional uint64 save_token = 12;
}
message ComponentExternalReferenceArchive {
required uint64 component_identifier = 1;
optional uint64 object_identifier = 2;
optional bool is_weak = 3;
}
message ObjectUUIDMapEntryArchive {
required uint64 identifier = 1;
required bytes uuid = 2;
}
message UUIDArchive {
required uint64 lower = 1;
required uint64 upper = 2;
}"#;
    let lib = fs::read_to_string("src/lib.rs")?;
    if !CANONICAL
        .iter()
        .all(|declaration| canonical.contains(declaration) || tsp.contains(declaration))
        || projection_schema != EXPECTED_PROJECTION_SCHEMA
        || projection.contains("repeated ")
        || projection.len() > 2 * 1024
        || lib
            .matches("#[doc(hidden)]\npub mod buffa_package_metadata_generated {")
            .count()
            != 1
    {
        return Err("PackageMetadata projection/codec drifted from canonical TSP registry fields, exceeded its source budget, exposed generated repeated storage, or introduced generated/Prost encoding".into());
    }
    Ok(())
}
