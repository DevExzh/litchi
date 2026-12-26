use std::{error::Error, fs, path::Path};

use super::super::lexed_source::rust_code_marker_count;
use super::proto::{proto_field, proto_message_block, proto_nested_message_block, sha256_hex};
use super::rust::rust_string_literal_count;

pub(super) fn enforce_pages_hidden_state_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    // Keep the hidden-axis sidecar tied to the native archive declarations.
    // The selected repeated fields are intentionally represented as opaque
    // envelopes here; the handwritten codec owns their bounded traversal and
    // source-preserving rewrite semantics.
    const TABLE_INFO_FIELDS: [&str; 4] = [
        "required .TSD.DrawableArchive super = 1;",
        "required .TSP.Reference tableModel = 2;",
        "optional .TSP.Reference view_column_row_uids = 6;",
        "optional .TSP.UUID hidden_states_uuid = 8;",
    ];
    const TABLE_MODEL_FIELDS: [&str; 11] = [
        "required uint32 number_of_rows = 6;",
        "required uint32 number_of_columns = 7;",
        "optional uint32 number_of_hidden_rows = 14;",
        "optional uint32 number_of_hidden_columns = 15;",
        "optional .TSP.Reference hidden_state_formula_owner_for_columns = 34;",
        "optional .TSP.Reference hidden_state_formula_owner_for_rows = 35;",
        "optional uint32 number_of_filtered_rows = 40;",
        "optional uint32 number_of_user_hidden_rows = 41;",
        "optional uint32 number_of_user_hidden_columns = 42;",
        "optional .TSP.Reference base_column_row_uids = 46;",
        "optional .TST.HiddenStatesOwnerArchive hidden_states_owner = 70;",
    ];
    const OWNER_FIELDS: [&str; 2] = [
        "required .TSP.UUID owner_uid = 1;",
        "repeated .TST.HiddenStatesArchive hidden_states = 2;",
    ];
    const HIDDEN_STATES_FIELDS: [&str; 3] = [
        "required .TSP.UUID hidden_states_uid = 1;",
        "required .TST.HiddenStateExtentArchive column_hidden_state_extent = 2;",
        "required .TST.HiddenStateExtentArchive row_hidden_state_extent = 3;",
    ];
    const EXTENT_FIELDS: [&str; 5] = [
        "required .TSP.UUID hidden_state_extent_uid = 1;",
        "repeated .TST.HiddenStateExtentArchive.RowOrColumnState base_hidden_states = 2;",
        "required .TST.HiddenStateExtentArchive.RowOrColumnDirection row_or_column_direction = 3;",
        "optional bool needs_to_update_filter_set_for_import = 6 [default = false];",
        "optional .TSP.Reference filter_set = 8;",
    ];
    const ROW_STATE_FIELDS: [&str; 4] = [
        "required .TSP.UUID row_or_column_uid = 1;",
        "optional bool user_hidden = 2;",
        "optional bool filtered = 3;",
        "optional bool pivot_hidden = 4;",
    ];
    const UID_MAP_FIELDS: [&str; 6] = [
        "repeated .TSP.UUID sorted_column_uids = 1;",
        "repeated uint32 column_index_for_uid = 2;",
        "repeated uint32 column_uid_for_index = 3;",
        "repeated .TSP.UUID sorted_row_uids = 4;",
        "repeated uint32 row_index_for_uid = 5;",
        "repeated uint32 row_uid_for_index = 6;",
    ];
    const FORMULA_OWNER_DEPENDENCY_FIELDS: [&str; 5] = [
        "required .TSP.UUID formula_owner_uid = 1;",
        "required uint32 internal_formula_owner_id = 2;",
        "optional uint32 owner_kind = 3 [default = 0];",
        "optional .TSP.Reference formula_owner = 11;",
        "optional .TSP.UUID base_owner_uid = 12;",
    ];
    const HIDDEN_FORMULA_OWNER_FIELDS: [&str; 2] = [
        "optional .TSP.CFUUIDArchive owner_id = 1;",
        "optional bool needs_to_update_filter_set_for_import = 3 [default = false];",
    ];
    const FILTER_SET_FIELDS: [&str; 4] = [
        "optional .TST.FilterSetArchive.FilterSetType type = 1 [default = FilterSetArchiveTypeAll];",
        "optional bool is_enabled = 2 [default = true];",
        "optional bool needs_formula_rewrite_for_import = 4 [default = false];",
        "repeated uint32 filter_offsets = 5;",
    ];
    const CFUUID_FIELDS: [&str; 5] = [
        "optional bytes uuid_bytes = 1;",
        "optional uint32 uuid_w0 = 2;",
        "optional uint32 uuid_w1 = 3;",
        "optional uint32 uuid_w2 = 4;",
        "optional uint32 uuid_w3 = 5;",
    ];
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaPagesHiddenStateProjection;\n\
message Uuid {\n\
required uint64 lower = 1;\n\
required uint64 upper = 2;\n\
}\n\
message Reference {\n\
required uint64 identifier = 1;\n\
optional int32 deprecated_type = 2;\n\
optional bool deprecated_is_external = 3;\n\
}\n\
message CFUUIDArchive {\n\
optional bytes uuid_bytes = 1;\n\
optional uint32 uuid_w0 = 2;\n\
optional uint32 uuid_w1 = 3;\n\
optional uint32 uuid_w2 = 4;\n\
optional uint32 uuid_w3 = 5;\n\
}\n\
message FormulaOwnerDependenciesArchive {\n\
required bytes formula_owner_uid = 1;\n\
required uint32 internal_formula_owner_id = 2;\n\
optional uint32 owner_kind = 3;\n\
optional bytes formula_owner = 11;\n\
optional bytes base_owner_uid = 12;\n\
}\n\
message ColumnRowUidMapArchive {\n\
}\n\
message HiddenStateFormulaOwnerArchive {\n\
optional bytes owner_id = 1;\n\
optional bool needs_to_update_filter_set_for_import = 3;\n\
}\n\
message FilterSetArchive {\n\
optional int32 type = 1;\n\
optional bool is_enabled = 2;\n\
optional bool needs_formula_rewrite_for_import = 4;\n\
}\n\
message TableInfoArchive {\n\
optional bytes super = 1;\n\
optional bytes table_model = 2;\n\
optional bytes view_column_row_uids = 6;\n\
optional bytes hidden_states_uuid = 8;\n\
}\n\
message TableModelArchive {\n\
optional uint32 number_of_rows = 6;\n\
optional uint32 number_of_columns = 7;\n\
optional uint32 number_of_hidden_rows = 14;\n\
optional uint32 number_of_hidden_columns = 15;\n\
optional bytes hidden_state_formula_owner_for_columns = 34;\n\
optional bytes hidden_state_formula_owner_for_rows = 35;\n\
optional uint32 number_of_user_hidden_rows = 41;\n\
optional uint32 number_of_user_hidden_columns = 42;\n\
optional uint32 number_of_filtered_rows = 40;\n\
optional bytes base_column_row_uids = 46;\n\
optional bytes hidden_states_owner = 70;\n\
}\n\
message HiddenStatesOwnerArchive {\n\
required bytes owner_uid = 1;\n\
}\n\
message HiddenStatesArchive {\n\
required bytes hidden_states_uid = 1;\n\
required bytes column_hidden_state_extent = 2;\n\
required bytes row_hidden_state_extent = 3;\n\
}\n\
message HiddenStateExtentArchive {\n\
required bytes hidden_state_extent_uid = 1;\n\
required int32 row_or_column_direction = 3;\n\
optional bool needs_to_update_filter_set_for_import = 6;\n\
optional bytes filter_set = 8;\n\
}\n\
message RowOrColumnState {\n\
required bytes row_or_column_uid = 1;\n\
optional bool user_hidden = 2;\n\
optional bool filtered = 3;\n\
optional bool pivot_hidden = 4;\n\
}";
    const EXPECTED_PROJECTION_BYTES: usize = 3_043;
    const EXPECTED_PROJECTION_DIGEST: &str =
        "a95c09076d1d35556287828365a21049f37f839b1289f7f2f591457cf649b713";
    // Hash the complete selected native message blocks in addition to checking
    // individual fields.  This keeps a compatible-looking field spelling from
    // silently changing defaults, nested declarations, or unknown-field
    // topology without coupling this guard to declaration order in the source
    // files.  Formatting-only changes intentionally require an explicit
    // provenance review because the source itself is part of the contract.
    const EXPECTED_NATIVE_MESSAGE_DIGESTS: [(&str, &str); 13] = [
        (
            "TSP.UUID",
            "b5cd8b21efc69c6af171a822ad50c1745a6bba1e46a9c9956b12c849e8843b7c",
        ),
        (
            "TSP.Reference",
            "f6738dbdfeb79896b045e8666fca563ab3e73238568468a7062834b9dcbe02fc",
        ),
        (
            "TSP.CFUUIDArchive",
            "47e505d0be05e21c6d1f4822f332a209945295d1f7fcc6070ca68d2f452f0ddd",
        ),
        (
            "TST.TableInfoArchive",
            "85bb994a30962432c2e0ae65acfddb3b06c570e29716b34e87cd3d1493f779c4",
        ),
        (
            "TST.TableModelArchive",
            "638757a1e084067397c6e02c3dafc46e5613915d729efdd2e2ddb0c040e2e91b",
        ),
        (
            "TST.HiddenStatesOwnerArchive",
            "7749832b0634b14eb36fa4e3709ba1a7480afb0b584c80014a05e81f73e624db",
        ),
        (
            "TST.HiddenStatesArchive",
            "2f8d1ae25ba8e51c41ae0fe177232dd4a871f9a49c4b86691d82a16c4aeabf9f",
        ),
        (
            "TST.HiddenStateExtentArchive",
            "a6607ac6455dbde6702628a236101e3dd96776ec80110c9dee0f4e8892010f11",
        ),
        (
            "TST.HiddenStateExtentArchive.RowOrColumnState",
            "9e8b4938390a59f05b574d71242eda207ab77fc7a2a73cd3da6698a1907e80dc",
        ),
        (
            "TST.ColumnRowUIDMapArchive",
            "a08dd613500ecf8e347f5acc0aa72d2a3bdd2749d6bd066d18e4242c34090120",
        ),
        (
            "TST.HiddenStateFormulaOwnerArchive",
            "0a7a126909e2ce14345fcdd0c66a686373460def0250229e0348f30c8016b9b5",
        ),
        (
            "TST.FilterSetArchive",
            "ed7923e10de43f377c192d6c32aabe11cca9a67a0d2949ec3d4ca6ccbb8e206d",
        ),
        (
            "TSCE.FormulaOwnerDependenciesArchive",
            "317cb5316938889f128486f18c5fa7d6940d1392a5f59486dba30c19053979e9",
        ),
    ];
    const SHARED_MODULE_DECLARATION: &str = "pub mod buffa_pages_hidden_state_generated {";
    const PRIVATE_INCLUDE_PATH: &str =
        "\"/buffa-pages-hidden-state/iwa_pages_hidden_state_buffa_protos.rs\"";
    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let tst = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let tsce = fs::read_to_string(proto_directory.join("TSCEArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSTPagesHiddenStateProjection.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let expected_schema = PROJECTION_SCHEMA
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let projection_digest = sha256_hex(&projection);
    let Some(uuid) = proto_message_block(&tsp, "UUID") else {
        return Err("hidden-state provenance lost TSP.UUID".into());
    };
    let Some(reference) = proto_message_block(&tsp, "Reference") else {
        return Err("hidden-state provenance lost TSP.Reference".into());
    };
    let Some(table_info) = proto_message_block(&tst, "TableInfoArchive") else {
        return Err("hidden-state provenance lost TST.TableInfoArchive".into());
    };
    let Some(table_model) = proto_message_block(&tst, "TableModelArchive") else {
        return Err("hidden-state provenance lost TST.TableModelArchive".into());
    };
    let Some(owner) = proto_message_block(&tst, "HiddenStatesOwnerArchive") else {
        return Err("hidden-state provenance lost TST.HiddenStatesOwnerArchive".into());
    };
    let Some(hidden_states) = proto_message_block(&tst, "HiddenStatesArchive") else {
        return Err("hidden-state provenance lost TST.HiddenStatesArchive".into());
    };
    let Some(extent) = proto_message_block(&tst, "HiddenStateExtentArchive") else {
        return Err("hidden-state provenance lost TST.HiddenStateExtentArchive".into());
    };
    let Some(row_state) = proto_nested_message_block(&tst, "RowOrColumnState") else {
        return Err("hidden-state provenance lost nested RowOrColumnState".into());
    };
    let Some(uid_map) = proto_message_block(&tst, "ColumnRowUIDMapArchive") else {
        return Err("hidden-state provenance lost TST.ColumnRowUIDMapArchive".into());
    };
    let Some(formula_owner_dependencies) =
        proto_message_block(&tsce, "FormulaOwnerDependenciesArchive")
    else {
        return Err("hidden-state provenance lost TSCE.FormulaOwnerDependenciesArchive".into());
    };
    let Some(hidden_formula_owner) = proto_message_block(&tst, "HiddenStateFormulaOwnerArchive")
    else {
        return Err("hidden-state provenance lost TST.HiddenStateFormulaOwnerArchive".into());
    };
    let Some(filter_set) = proto_message_block(&tst, "FilterSetArchive") else {
        return Err("hidden-state provenance lost TST.FilterSetArchive".into());
    };
    let Some(cfuuid) = proto_message_block(&tsp, "CFUUIDArchive") else {
        return Err("hidden-state provenance lost TSP.CFUUIDArchive".into());
    };
    let native_message_blocks = [
        ("TSP.UUID", uuid),
        ("TSP.Reference", reference),
        ("TSP.CFUUIDArchive", cfuuid),
        ("TST.TableInfoArchive", table_info),
        ("TST.TableModelArchive", table_model),
        ("TST.HiddenStatesOwnerArchive", owner),
        ("TST.HiddenStatesArchive", hidden_states),
        ("TST.HiddenStateExtentArchive", extent),
        ("TST.HiddenStateExtentArchive.RowOrColumnState", row_state),
        ("TST.ColumnRowUIDMapArchive", uid_map),
        ("TST.HiddenStateFormulaOwnerArchive", hidden_formula_owner),
        ("TST.FilterSetArchive", filter_set),
        (
            "TSCE.FormulaOwnerDependenciesArchive",
            formula_owner_dependencies,
        ),
    ];
    for ((name, block), (expected_name, expected_digest)) in native_message_blocks
        .iter()
        .zip(EXPECTED_NATIVE_MESSAGE_DIGESTS.iter())
    {
        if name != expected_name {
            return Err(format!(
                "hidden-state native message digest table mispaired {name} with {expected_name}"
            )
            .into());
        }
        let digest = sha256_hex(block);
        if digest != *expected_digest {
            return Err(format!(
                "hidden-state native message {name} digest {digest} does not match reviewed digest {expected_digest}"
            )
            .into());
        }
    }
    if !TABLE_INFO_FIELDS
        .iter()
        .all(|field| proto_field(table_info, field) == 1)
        || !TABLE_MODEL_FIELDS
            .iter()
            .all(|field| proto_field(table_model, field) == 1)
        || !OWNER_FIELDS
            .iter()
            .all(|field| proto_field(owner, field) == 1)
        || !HIDDEN_STATES_FIELDS
            .iter()
            .all(|field| proto_field(hidden_states, field) == 1)
        || !EXTENT_FIELDS
            .iter()
            .all(|field| proto_field(extent, field) == 1)
        || !ROW_STATE_FIELDS
            .iter()
            .all(|field| proto_field(row_state, field) == 1)
        || !UID_MAP_FIELDS
            .iter()
            .all(|field| proto_field(uid_map, field) == 1)
        || !FORMULA_OWNER_DEPENDENCY_FIELDS
            .iter()
            .all(|field| proto_field(formula_owner_dependencies, field) == 1)
        || !HIDDEN_FORMULA_OWNER_FIELDS
            .iter()
            .all(|field| proto_field(hidden_formula_owner, field) == 1)
        || !FILTER_SET_FIELDS
            .iter()
            .all(|field| proto_field(filter_set, field) == 1)
        || !CFUUID_FIELDS
            .iter()
            .all(|field| proto_field(cfuuid, field) == 1)
        || projection_schema != expected_schema
        || projection_digest != EXPECTED_PROJECTION_DIGEST
        || projection.len() != EXPECTED_PROJECTION_BYTES
        || projection_schema.contains("repeated ")
        || !lib.contains("#[doc(hidden)]\npub mod buffa_pages_hidden_state_generated {")
        || rust_code_marker_count(&lib, SHARED_MODULE_DECLARATION) != 1
        || rust_string_literal_count(&lib, PRIVATE_INCLUDE_PATH) != 1
    {
        return Err(
            "Pages hidden-state projection/codec drifted from canonical TSP/TST message digests/contracts, lost handwritten preflight before private lazy Buffa views, exposed generated repeated storage, or introduced Prost/owned-view production ingress"
                .into(),
        );
    }
    Ok(())
}
