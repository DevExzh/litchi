use std::{error::Error, fs, path::Path};

use super::proto::{proto_field, proto_message_block, proto_nested_message_block, sha256_hex};

pub(super) fn enforce_table_cell_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const REQUIRED_CANONICAL: [&str; 18] = [
        "message TileRowInfo {",
        "message TileStorage {",
        "message TableDataList {",
        "message TableDataListSegment {",
        "message HeaderStorageBucket {",
        "message HeaderStorage {",
        "message DataStore {",
        "message TableModelArchive {",
        "message CellRecordExpandedArchive {",
        "message CellRecordTileArchive {",
        "message RangeBackDependencyArchive {",
        "message RangePrecedentsTileArchive {",
        "message FormulaOwnerDependenciesArchive {",
        "message DependencyTrackerArchive {",
        "message CalculationEngineArchive {",
        "repeated .TST.TileRowInfo rowInfos = 5;",
        "repeated .TSP.Reference formula_owner_dependencies = 6;",
        "required .TSCE.DependencyTrackerArchive dependency_tracker = 2;",
    ];
    const STORAGE_CANONICAL_FIELDS: &[&str] = &[
        "required string table_id = 1;",
        "required .TST.DataStore base_data_store = 4;",
        "required uint32 number_of_rows = 6;",
        "required uint32 number_of_columns = 7;",
        "required string table_name = 8;",
        "optional .TSP.Reference hidden_state_formula_owner_for_columns = 34;",
        "optional .TSP.Reference hidden_state_formula_owner_for_rows = 35;",
        "optional .TSP.CFUUIDArchive conditional_style_formula_owner_id = 39;",
        "optional .TSP.Reference pivot_owner = 85;",
        "optional .TSP.Reference category_owner = 86;",
        "optional .TSCE.SpillOwnerArchive spill_owner = 93;",
        "required .TST.HeaderStorage rowHeaders = 1;",
        "required .TSP.Reference columnHeaders = 2;",
        "required .TST.TileStorage tiles = 3;",
        "required .TSP.Reference stringTable = 4;",
        "required .TSP.Reference styleTable = 5;",
        "required .TSP.Reference formula_table = 6;",
        "required uint32 nextRowStripID = 7;",
        "required uint32 nextColumnStripID = 8;",
        "required .TST.TableRBTree rowTileTree = 9;",
        "required .TST.TableRBTree columnTileTree = 10;",
        "required .TSP.Reference format_table_pre_bnc = 11;",
        "optional .TSP.Reference formulaErrorTable = 12;",
        "optional .TSP.Reference merge_region_map = 13;",
        "optional uint32 storage_version_pre_bnc = 14;",
        "optional .TSP.Reference deprecated_custom_format_table = 15;",
        "optional .TSP.Reference multipleChoiceListFormatTable = 16;",
        "optional .TSP.Reference rich_text_table = 17;",
        "optional .TSP.Reference conditionalstyletable = 18;",
        "optional .TSP.Reference commentStorageTable = 19;",
        "optional .TSP.Reference importWarningSetTable = 20;",
        "optional .TSP.Reference control_cell_spec_table = 21;",
        "optional .TSP.Reference format_table = 22;",
        "repeated .TST.TileStorage.Tile tiles = 1;",
        "required uint32 tileid = 1;",
        "required .TSP.Reference tile = 2;",
        "optional uint32 tile_size = 2;",
        "optional bool should_use_wide_rows = 3;",
        "required uint32 maxColumn = 1;",
        "required uint32 maxRow = 2;",
        "required uint32 numCells = 3;",
        "required uint32 numrows = 4;",
        "repeated .TST.TileRowInfo rowInfos = 5;",
        "optional uint32 storage_version = 6;",
        "optional bool last_saved_in_BNC = 7;",
        "optional bool should_use_wide_rows = 8;",
        "required uint32 tile_row_index = 1;",
        "required uint32 cell_count = 2;",
        "required bytes cell_storage_buffer_pre_bnc = 3;",
        "required bytes cell_offsets_pre_bnc = 4;",
        "optional uint32 storage_version = 5;",
        "optional bytes cell_storage_buffer = 6;",
        "optional bytes cell_offsets = 7;",
        "optional bool has_wide_offsets = 8;",
        "required uint32 bucketHashFunction = 1;",
        "repeated .TSP.Reference buckets = 2;",
        "repeated .TST.HeaderStorageBucket.Header headers = 2;",
        "required uint32 index = 1;",
        "required float size = 2;",
        "required uint32 hidingState = 3;",
        "required uint32 numberOfCells = 4;",
        "optional .TSP.Reference cell_style = 5;",
        "optional .TSP.Reference text_style = 6;",
        "required .TST.TableDataList.ListType listType = 1;",
        "required uint32 nextListID = 2;",
        "repeated .TST.TableDataList.ListEntry entries = 3;",
        "repeated .TSP.Reference segments = 4;",
        "optional bool is_new_for_bnc = 5;",
        "required uint32 key = 1;",
        "required uint32 refcount = 2;",
        "optional string string = 3;",
        "optional .TSP.Reference reference = 4;",
        "optional .TSCE.FormulaArchive formula = 5;",
        "optional .TSK.FormatStructArchive format = 6;",
        "optional .TSK.CustomFormatArchive custom_format = 8;",
        "optional .TSP.Reference rich_text_payload = 9;",
        "optional .TSP.Reference comment_storage = 10;",
        "optional .TST.ImportWarningSetArchive import_warning_set = 11;",
        "optional .TST.CellSpecArchive cell_spec = 12;",
        "required .TST.TableDataList.ListType list_type = 1;",
        "required .TSP.Range key_range = 2;",
    ];
    const DEPENDENCY_CANONICAL_FIELDS: &[&str] = &[
        "optional bool base_date_1904 = 1;",
        "required .TSCE.DependencyTrackerArchive dependency_tracker = 2;",
        "optional .TSP.Reference named_reference_manager = 3;",
        "optional .TSP.Reference remote_data_store = 12;",
        "optional .TSP.Reference header_name_manager = 14;",
        "optional .TSP.Reference refs_to_dirty = 15;",
        "optional .TSCE.OwnerIDMapArchive owner_id_map = 3;",
        "optional uint64 number_of_formulas = 5;",
        "repeated .TSP.Reference formula_owner_dependencies = 6;",
        "required .TSP.UUID formula_owner_uid = 1;",
        "required uint32 internal_formula_owner_id = 2;",
        "optional uint32 owner_kind = 3 [default = 0];",
        "optional .TSCE.CellDependenciesExpandedArchive cell_dependencies = 4;",
        "optional .TSCE.RangeDependenciesArchive range_dependencies = 5;",
        "optional .TSCE.VolatileDependenciesExpandedArchive volatile_dependencies = 6;",
        "optional .TSCE.SpanningDependenciesExpandedArchive spanning_column_dependencies = 7;",
        "optional .TSCE.SpanningDependenciesExpandedArchive spanning_row_dependencies = 8;",
        "optional .TSCE.WholeOwnerDependenciesExpandedArchive whole_owner_dependencies = 9;",
        "optional .TSCE.CellErrorsArchive cell_errors = 10;",
        "optional .TSP.Reference formula_owner = 11;",
        "optional .TSP.UUID base_owner_uid = 12;",
        "optional .TSCE.CellDependenciesTiledArchive tiled_cell_dependencies = 13;",
        "optional .TSCE.UuidReferencesArchive uuid_references = 14;",
        "optional .TSCE.RangeDependenciesTiledArchive tiled_range_dependencies = 15;",
        "optional .TSCE.CellSpillSizesArchive spill_range_sizes = 16;",
        "required uint32 column = 1;",
        "required uint32 row = 2;",
        "optional uint64 dirty_self_plus_precedents_count = 3 [default = 0];",
        "optional bool is_in_a_cycle = 4 [default = false];",
        "optional bool has_calculated_precedents = 5 [default = false];",
        "optional .TSCE.ExpandedEdgesArchive expanded_edges = 6;",
        "repeated .TSCE.CellRecordExpandedArchive cell_record = 1;",
        "repeated .TSCE.RangeBackDependencyArchive back_dependency = 2;",
        "required uint32 internal_owner_id = 1;",
        "required uint32 tile_column_begin = 2;",
        "required uint32 tile_row_begin = 3;",
        "repeated .TSCE.CellRecordExpandedArchive cell_records = 4;",
        "required uint32 cell_coord_row = 1;",
        "required uint32 cell_coord_column = 2;",
        "optional .TSCE.RangeReferenceArchive range_reference = 3;",
        "optional .TSCE.InternalRangeReferenceArchive internal_range_reference = 4;",
        "required uint32 to_owner_id = 1;",
        "repeated .TSCE.RangePrecedentsTileArchive.FromToRangeArchive from_to_range = 2;",
        "required .TSCE.CellCoordinateArchive from_coord = 1;",
        "required .TSCE.CellRectArchive refers_to_rect = 2;",
        "repeated .TSP.Reference cell_record_tiles = 1;",
        "repeated .TSP.Reference range_precedents_tile = 1;",
        "repeated uint32 edge_without_owner_rows = 1;",
        "repeated uint32 edge_without_owner_columns = 2;",
        "repeated uint32 edge_with_owner_rows = 3;",
        "repeated uint32 edge_with_owner_columns = 4;",
        "repeated uint32 internal_owner_id_for_edge = 5;",
        "optional fixed32 packedData = 1;",
        "required .TSCE.CellCoordinateArchive origin = 1;",
        "required .TSCE.ColumnRowSize size = 2;",
        "required .TSP.CFUUIDArchive table_id = 1;",
        "required .TSCE.RangeCoordinateArchive range = 2;",
    ];
    const TSP_CANONICAL_FIELDS: &[&str] = &[
        "required uint64 identifier = 1;",
        "optional int32 deprecated_type = 2;",
        "optional bool deprecated_is_external = 3;",
        "required uint32 location = 1;",
        "required uint32 length = 2;",
        "required uint64 lower = 1;",
        "required uint64 upper = 2;",
        "optional bytes uuid_bytes = 1;",
        "optional uint32 uuid_w0 = 2;",
        "optional uint32 uuid_w1 = 3;",
        "optional uint32 uuid_w2 = 4;",
        "optional uint32 uuid_w3 = 5;",
    ];
    const DEPENDENCY_PROJECTION_MESSAGES: &[&str] = &[
        "message ExpandedEdgesArchive {}",
        "message CellCoordinateArchive {\n  optional fixed32 packed_data = 1;\n  optional uint32 column = 2;\n  optional uint32 row = 3;\n}",
        "message ColumnRowSize {\n  optional uint32 num_columns = 1;\n  optional uint32 num_rows = 2;\n}",
        "message CellRectArchive {\n  required bytes origin = 1;\n  required bytes size = 2;\n}",
        "message CFUUIDArchive {\n  optional bytes uuid_bytes = 1;\n  optional uint32 uuid_w0 = 2;\n  optional uint32 uuid_w1 = 3;\n  optional uint32 uuid_w2 = 4;\n  optional uint32 uuid_w3 = 5;\n}",
        "message RangeReferenceArchive {\n  required bytes table_id = 1;\n  required uint32 top_left_column = 2;\n  required uint32 top_left_row = 3;\n  required uint32 bottom_right_column = 4;\n  required uint32 bottom_right_row = 5;\n}",
        "message RangeCoordinateArchive {\n  required uint32 top_left_column = 1;\n  required uint32 top_left_row = 2;\n  required uint32 bottom_right_column = 3;\n  required uint32 bottom_right_row = 4;\n}",
        "message InternalRangeReferenceArchive {\n  required uint32 owner_id = 1;\n  required bytes range = 2;\n}",
    ];
    let tst = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let tsce = fs::read_to_string(proto_directory.join("TSCEArchives.proto"))?;
    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let canonical = format!("{tst}\n{tsce}");
    let storage =
        fs::read_to_string(projection_directory.join("TSTTableCellStorageArchive.proto"))?;
    let dependency =
        fs::read_to_string(projection_directory.join("TSCETableCellDependenciesArchive.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    if !REQUIRED_CANONICAL
        .iter()
        .all(|declaration| canonical.contains(declaration))
        || !STORAGE_CANONICAL_FIELDS
            .iter()
            .all(|field| tst.contains(field))
        || !DEPENDENCY_CANONICAL_FIELDS
            .iter()
            .all(|field| tsce.contains(field))
        || !TSP_CANONICAL_FIELDS.iter().all(|field| tsp.contains(field))
        || !DEPENDENCY_PROJECTION_MESSAGES
            .iter()
            .all(|message| dependency.matches(message).count() == 1)
        || storage.contains("repeated ")
        || dependency.contains("repeated ")
        || storage.len() > 5 * 1024
        || dependency.len() > 5 * 1024
        || !lib.contains("pub mod buffa_numbers_table_cell_storage_generated {")
        || !lib.contains("pub mod buffa_numbers_table_cell_dependency_generated {")
    {
        return Err("Numbers table-cell projections/codecs drifted from canonical TST/TSCE envelopes, exceeded source budgets, exposed repeated generated storage, or introduced production encoding".into());
    }
    Ok(())
}

pub(super) fn enforce_numbers_table_data_list_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    // These are the native TST routes that reach the two strict list codecs:
    // 6005/6201 carry TableDataList and 6011 carries TableDataListSegment.
    // Keep the IDs explicit here even though the wire schema itself has no
    // archive-type field; the workspace route checks below tie those IDs to
    // the application adapters when their sibling sources are present.
    const TABLE_DATA_LIST_NATIVE_IDS: [u32; 2] = [6005, 6201];
    const TABLE_DATA_LIST_SEGMENT_NATIVE_ID: u32 = 6011;

    const TST_TABLE_DATA_LIST_DIGEST: &str =
        "679dfddf38cfaf6164586de3fa1730e9c32793158db9cc5ccab882393bc4d26b";
    const TST_TABLE_DATA_LIST_SEGMENT_DIGEST: &str =
        "55134c3152ac35abbbd4b52bd737708bd23c9ea663fe8fd8edf25ada9585d8b0";
    const TSP_RANGE_DIGEST: &str =
        "98a79cc93228d486c83088884c21bcb2180ec18d58feba907516dc12f81bca24";
    const PROJECTION_TABLE_DATA_LIST_DIGEST: &str =
        "2aeff27e1e4284310c2bd88566eac5fdb754e62584f1f81df47a9741197225cc";
    const PROJECTION_TABLE_DATA_LIST_ENTRY_DIGEST: &str =
        "4d5af02897609de02ecaa66b48518d35467cb3f4209e195779530eb19102e0b7";
    const PROJECTION_TABLE_DATA_LIST_SEGMENT_DIGEST: &str =
        "81c497d1902a3f07684d753c28760c7ac5faf82ca0c70efb4eed78db483a7af6";

    const TST_TABLE_DATA_LIST_FIELDS: [&str; 5] = [
        "required .TST.TableDataList.ListType listType = 1;",
        "required uint32 nextListID = 2;",
        "repeated .TST.TableDataList.ListEntry entries = 3;",
        "repeated .TSP.Reference segments = 4;",
        "optional bool is_new_for_bnc = 5;",
    ];
    const TST_TABLE_DATA_LIST_ENTRY_FIELDS: [&str; 11] = [
        "required uint32 key = 1;",
        "required uint32 refcount = 2;",
        "optional string string = 3;",
        "optional .TSP.Reference reference = 4;",
        "optional .TSCE.FormulaArchive formula = 5;",
        "optional .TSK.FormatStructArchive format = 6;",
        "optional .TSK.CustomFormatArchive custom_format = 8;",
        "optional .TSP.Reference rich_text_payload = 9;",
        "optional .TSP.Reference comment_storage = 10;",
        "optional .TST.ImportWarningSetArchive import_warning_set = 11;",
        "optional .TST.CellSpecArchive cell_spec = 12;",
    ];
    const TST_TABLE_DATA_LIST_SEGMENT_FIELDS: [&str; 3] = [
        "required .TST.TableDataList.ListType list_type = 1;",
        "required .TSP.Range key_range = 2;",
        "repeated .TST.TableDataList.ListEntry entries = 3;",
    ];
    const TSP_RANGE_FIELDS: [&str; 2] = [
        "required uint32 location = 1;",
        "required uint32 length = 2;",
    ];
    const PROJECTION_TABLE_DATA_LIST_FIELDS: [&str; 3] = [
        "required int32 list_type = 1;",
        "required uint32 next_list_id = 2;",
        "optional bool is_new_for_bnc = 5;",
    ];
    const PROJECTION_TABLE_DATA_LIST_ENTRY_FIELDS: [&str; 11] = [
        "required uint32 key = 1;",
        "required uint32 ref_count = 2;",
        "optional string string_value = 3;",
        "optional bytes reference = 4;",
        "optional bytes formula = 5;",
        "optional bytes format = 6;",
        "optional bytes custom_format = 8;",
        "optional bytes rich_text_payload = 9;",
        "optional bytes comment_storage = 10;",
        "optional bytes import_warning_set = 11;",
        "optional bytes cell_spec = 12;",
    ];
    const PROJECTION_TABLE_DATA_LIST_SEGMENT_FIELDS: [&str; 2] = [
        "required int32 list_type = 1;",
        "required bytes key_range = 2;",
    ];

    let tst = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSTTableCellStorageArchive.proto"))?;
    let Some(table_data_list) = proto_message_block(&tst, "TableDataList") else {
        return Err("Numbers TableDataList provenance lost its canonical message block".into());
    };
    let Some(table_data_list_entry) = proto_nested_message_block(table_data_list, "ListEntry")
    else {
        return Err("Numbers TableDataList provenance lost its nested ListEntry block".into());
    };
    let Some(table_data_list_segment) = proto_message_block(&tst, "TableDataListSegment") else {
        return Err(
            "Numbers TableDataListSegment provenance lost its canonical message block".into(),
        );
    };
    let Some(range) = proto_message_block(&tsp, "Range") else {
        return Err("Numbers TableDataList provenance lost TSP.Range".into());
    };
    let Some(projection_table_data_list) = proto_message_block(&projection, "TableDataListArchive")
    else {
        return Err("Numbers TableDataList provenance lost its projection block".into());
    };
    let Some(projection_table_data_list_entry) =
        proto_message_block(&projection, "TableDataListEntryArchive")
    else {
        return Err("Numbers TableDataList provenance lost its entry projection block".into());
    };
    let Some(projection_table_data_list_segment) =
        proto_message_block(&projection, "TableDataListSegmentArchive")
    else {
        return Err("Numbers TableDataListSegment provenance lost its projection block".into());
    };

    let canonical_scope_ok = TST_TABLE_DATA_LIST_FIELDS
        .iter()
        .all(|field| proto_field(table_data_list, field) == 1)
        && TST_TABLE_DATA_LIST_ENTRY_FIELDS
            .iter()
            .all(|field| proto_field(table_data_list_entry, field) == 1)
        && TST_TABLE_DATA_LIST_SEGMENT_FIELDS
            .iter()
            .all(|field| proto_field(table_data_list_segment, field) == 1)
        && TSP_RANGE_FIELDS
            .iter()
            .all(|field| proto_field(range, field) == 1)
        && sha256_hex(table_data_list) == TST_TABLE_DATA_LIST_DIGEST
        && sha256_hex(table_data_list_segment) == TST_TABLE_DATA_LIST_SEGMENT_DIGEST
        && sha256_hex(range) == TSP_RANGE_DIGEST;
    let projection_scope_ok = PROJECTION_TABLE_DATA_LIST_FIELDS
        .iter()
        .all(|field| proto_field(projection_table_data_list, field) == 1)
        && PROJECTION_TABLE_DATA_LIST_ENTRY_FIELDS
            .iter()
            .all(|field| proto_field(projection_table_data_list_entry, field) == 1)
        && PROJECTION_TABLE_DATA_LIST_SEGMENT_FIELDS
            .iter()
            .all(|field| proto_field(projection_table_data_list_segment, field) == 1)
        && !projection_table_data_list_segment.contains("repeated ")
        && sha256_hex(projection_table_data_list) == PROJECTION_TABLE_DATA_LIST_DIGEST
        && sha256_hex(projection_table_data_list_entry) == PROJECTION_TABLE_DATA_LIST_ENTRY_DIGEST
        && sha256_hex(projection_table_data_list_segment)
            == PROJECTION_TABLE_DATA_LIST_SEGMENT_DIGEST;

    let wire_owner_path = Path::new("../litchi-numbers-wire/src/table_data_list.rs");
    let adapter_paths = [Path::new("../litchi-numbers/src/package/extractor.rs")];
    // Candidate routing and root/segment publication live in the borrowed
    // Numbers wire coordinator. Each adapter keeps its decoder, budget, and
    // converter hooks but delegates the topology walk to
    // `table_data_list::read_list`.
    let wire_table_data_list_markers = [
        "pub const TABLE_DATA_LIST_MESSAGE_KIND: u32 = 6_005;",
        "pub const NATIVE_TABLE_DATA_LIST_MESSAGE_KIND: u32 = 6_201;",
        "pub const TABLE_DATA_LIST_SEGMENT_MESSAGE_KIND: u32 = 6_011;",
        "pub fn read_list<",
    ];
    let adapter_wire_import_marker = "litchi_numbers_wire::table_data_list";
    let adapter_read_list_marker = "read_list(";
    let legacy_root_filter_markers = [
        format!(
            ".filter(|message| message.type_ == {} || message.type_ == {})",
            TABLE_DATA_LIST_NATIVE_IDS[0], TABLE_DATA_LIST_NATIVE_IDS[1]
        ),
        ".filter(|message| message.type_ == 6_005 || message.type_ == 6_201)".to_owned(),
    ];
    let legacy_segment_filter_markers = [
        format!(
            ".filter(|message| message.type_ == {})",
            TABLE_DATA_LIST_SEGMENT_NATIVE_ID
        ),
        ".filter(|message| message.type_ == 6_011)".to_owned(),
    ];

    let adapter_sources = adapter_paths
        .iter()
        .filter(|path| path.is_file())
        .map(|path| Ok(fs::read_to_string(path)?))
        .collect::<Result<Vec<_>, Box<dyn Error>>>()?;
    let wire_owner_source = if wire_owner_path.is_file() {
        Some(fs::read_to_string(wire_owner_path)?)
    } else {
        None
    };
    let wire_scope_ok = if adapter_sources.is_empty() {
        // A standalone iwa-protos checkout may contain no sibling adapter.
        // When no adapter is present, there is no route claim to validate.
        wire_owner_source.as_ref().is_none_or(|source| {
            wire_table_data_list_markers
                .iter()
                .all(|marker| source.matches(marker).count() == 1)
        })
    } else {
        wire_owner_source.as_ref().is_some_and(|source| {
            wire_table_data_list_markers
                .iter()
                .all(|marker| source.matches(marker).count() == 1)
        })
    };
    let adapters_scope_ok = adapter_sources.iter().all(|source| {
        let legacy_filter_absent = legacy_root_filter_markers
            .iter()
            .chain(legacy_segment_filter_markers.iter())
            .all(|marker| !source.contains(marker));
        source.contains(adapter_wire_import_marker)
            && source.contains(adapter_read_list_marker)
            && legacy_filter_absent
    });
    let route_scope_ok = wire_scope_ok && adapters_scope_ok;

    if !canonical_scope_ok || !projection_scope_ok || !route_scope_ok {
        return Err(
            "Numbers TableDataList/TableDataListSegment provenance drifted: native 6005/6201/6011 routes, message-scoped fields/digests, entries=3, key_range, or parsed segment fields no longer match"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_formula_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const CANONICAL: &[&str] = &[
        "message FormulaArchive {",
        "required .TSCE.ASTNodeArrayArchive AST_node_array = 1;",
        "optional uint32 host_column = 2;",
        "optional uint32 host_row = 3;",
        "message ASTNodeArrayArchive {",
        "repeated .TSCE.ASTNodeArrayArchive.ASTNodeArchive AST_node = 1;",
        "message ASTNodeArchive {",
        "required .TSCE.ASTNodeArrayArchive.ASTNodeType AST_node_type = 1;",
        "optional uint32 AST_function_node_index = 2;",
        "optional uint32 AST_function_node_numArgs = 3;",
        "optional double AST_number_node_number = 4;",
        "optional double AST_date_node_dateNum = 7;",
        "optional double AST_duration_node_unitNum = 8;",
        "optional uint32 AST_array_node_numCol = 11;",
        "optional uint32 AST_array_node_numRow = 12;",
        "optional uint32 AST_list_node_numArgs = 13;",
        "optional string AST_unknown_function_node_string = 17;",
        "optional uint32 AST_unknown_function_node_numArgs = 18;",
        "optional .TSCE.ASTNodeArrayArchive.ASTCategoryReferenceArchive AST_category_ref = 39;",
        "message CategoryReferenceArchive {",
        "required .TSP.UUID group_by_uid = 1;",
        "required .TSP.UUID column_uid = 2;",
        "optional .TSCE.PreserveColumnRowFlagsArchive preserve_flags = 7;",
        "optional .TSP.UUID relative_group_uid = 9;",
        "optional .TSP.UUID absolute_group_uid = 10;",
        "message PreserveColumnRowFlagsArchive {",
        "required bool begin_row_is_absolute = 1;",
        "required bool begin_column_is_absolute = 2;",
        "optional uint64 AST_number_node_decimal_low = 42;",
        "optional uint64 AST_number_node_decimal_high = 43;",
        "optional bool AST_boolean_node_boolean = 5;",
        "optional string AST_string_node_string = 6;",
        "optional bool AST_token_node_boolean = 10;",
        "optional .TSCE.ASTNodeArrayArchive.ASTLocalCellReferenceNodeArchive AST_local_cell_reference_node_reference = 15;",
        "optional .TSCE.ASTNodeArrayArchive.ASTColumnCoordinateArchive AST_column = 26;",
        "optional .TSCE.ASTNodeArrayArchive.ASTRowCoordinateArchive AST_row = 27;",
        "optional .TSCE.ASTNodeArrayArchive.ASTCrossTableReferenceExtraInfoArchive AST_cross_table_reference_extra_info = 28;",
        "optional .TSCE.ASTNodeArrayArchive.ASTStickyBits AST_sticky_bits = 33;",
        "optional .TSCE.ASTNodeArrayArchive.ASTColonTractArchive AST_colon_tract = 40;",
        "message ASTCrossTableReferenceExtraInfoArchive {",
        "required .TSP.CFUUIDArchive table_id = 1;",
        "message ASTStickyBits {",
        "required bool begin_row_is_absolute = 1;",
        "required bool begin_column_is_absolute = 2;",
        "required bool end_row_is_absolute = 3;",
        "required bool end_column_is_absolute = 4;",
        "message ASTColonTractArchive {",
        "required int32 range_begin = 1;",
        "optional int32 range_end = 2;",
        "required uint32 range_begin = 1;",
        "optional uint32 range_end = 2;",
        "repeated .TSCE.ASTNodeArrayArchive.ASTColonTractArchive.ASTColonTractRelativeRangeArchive relative_column = 1;",
        "repeated .TSCE.ASTNodeArrayArchive.ASTColonTractArchive.ASTColonTractRelativeRangeArchive relative_row = 2;",
        "repeated .TSCE.ASTNodeArrayArchive.ASTColonTractArchive.ASTColonTractAbsoluteRangeArchive absolute_column = 3;",
        "repeated .TSCE.ASTNodeArrayArchive.ASTColonTractArchive.ASTColonTractAbsoluteRangeArchive absolute_row = 4;",
        "optional bool preserve_rectangular = 5 [default = true];",
        "message ASTLocalCellReferenceNodeArchive {",
        "required uint32 row_handle = 1;",
        "required uint32 column_handle = 2;",
        "message ASTColumnCoordinateArchive {",
        "required sint32 column = 1;",
        "message ASTRowCoordinateArchive {",
        "required sint32 row = 1;",
    ];
    let canonical = fs::read_to_string(proto_directory.join("TSCEArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("TSCEFormulaArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    const EXPECTED_SCHEMA: &str = r#"syntax = "proto2";
package LitchiIwaFormulaProjection;
message FormulaArchive {
required bytes ast_node_array = 1;
optional uint32 host_column = 2;
optional uint32 host_row = 3;
optional bool host_column_is_negative = 4 [default = false];
optional bool host_row_is_negative = 5 [default = false];
optional bytes translation_flags = 6;
optional bytes host_table_uid = 7;
optional bytes host_column_uid = 8;
optional bytes host_row_uid = 9;
}
message ASTNodeArchive {
required int32 node_type = 1;
optional uint32 function_index = 2;
optional uint32 function_num_args = 3;
optional double number = 4;
optional bool boolean = 5;
optional string string = 6;
optional double date = 7;
optional double duration = 8;
optional bool token_boolean = 10;
optional uint32 array_num_col = 11;
optional uint32 array_num_row = 12;
optional uint32 list_num_args = 13;
optional bytes thunk_array = 14;
optional bytes local_cell_reference = 15;
optional bytes cross_table_cell_reference = 16;
optional string unknown_function_string = 17;
optional uint32 unknown_function_num_args = 18;
optional string whitespace = 25;
optional bytes column = 26;
optional bytes row = 27;
optional bytes cross_table_extra = 28;
optional bytes uid_coordinate = 30;
optional bytes sticky_bits = 33;
optional bytes tract_list = 38;
optional bytes category_ref = 39;
optional bytes colon_tract = 40;
optional uint64 decimal_low = 42;
optional uint64 decimal_high = 43;
}
message LocalCellReferenceArchive {
required uint32 row_handle = 1;
required uint32 column_handle = 2;
required uint32 row_is_sticky = 3;
required uint32 column_is_sticky = 4;
}
message ColumnCoordinateArchive {
required sint32 column = 1;
optional bool absolute = 2 [default = false];
}
message RowCoordinateArchive {
required sint32 row = 1;
optional bool absolute = 2 [default = false];
}
message CFUUIDArchive {
optional uint32 word0 = 2;
optional uint32 word1 = 3;
optional uint32 word2 = 4;
optional uint32 word3 = 5;
}
message CrossTableExtraArchive {
required bytes table_id = 1;
}
message StickyBitsArchive {
required bool begin_row_absolute = 1;
required bool begin_column_absolute = 2;
required bool end_row_absolute = 3;
required bool end_column_absolute = 4;
}
message RelativeRangeArchive {
required int32 begin = 1;
optional int32 end = 2;
}
message AbsoluteRangeArchive {
required uint32 begin = 1;
optional uint32 end = 2;
}"#;
    let lib = fs::read_to_string("src/lib.rs")?;
    if !CANONICAL.iter().all(|item| canonical.contains(item))
        || projection_schema != EXPECTED_SCHEMA
        || projection.contains("repeated ")
        || projection.len() > 4 * 1024
        || lib.matches("pub mod buffa_formula_generated {").count() != 1
        || !lib.contains("#[doc(hidden)]\npub mod buffa_formula_generated {")
    {
        return Err("FormulaArchive projection/codec drifted from canonical TSCE fields, exposed generated repeated storage, or introduced owned/generated decoding".into());
    }
    Ok(())
}
