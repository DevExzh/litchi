use std::{error::Error, fs, path::Path};

pub(super) fn enforce_group_node_category_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_DECLARATIONS: [&str; 2] =
        ["required uint64 lower = 1;", "required uint64 upper = 2;"];
    const TSCE_DECLARATIONS: [&str; 8] = [
        "required bool value = 1;",
        "required double value = 1;",
        "optional double value = 1;",
        "required string value = 1;",
        "optional .TSCE.BooleanCellValueArchive boolean_value = 2;",
        "optional .TSCE.DateCellValueArchive date_value = 3;",
        "optional .TSCE.NumberCellValueArchive number_value = 4;",
        "optional .TSCE.StringCellValueArchive string_value = 5;",
    ];
    const TST_DECLARATIONS: [&str; 3] = [
        "required .TSP.UUID group_uid = 1;",
        "repeated .TST.GroupByArchive.GroupNodeArchive child = 3;",
        "optional .TSCE.CellValueArchive group_cell_value = 7;",
    ];
    const PROJECTION_DECLARATIONS: [&str; 7] = [
        "required uint64 lower = 1;",
        "required uint64 upper = 2;",
        "required bool value = 1;",
        "required double value = 1;",
        "optional double value = 1;",
        "required string value = 1;",
        "message GroupNodeCategory {}",
    ];

    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let tsce = fs::read_to_string(proto_directory.join("TSCEArchives.proto"))?;
    let tst = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSTGroupNodeCategoryArchive.proto"))?;
    if !TSP_DECLARATIONS
        .iter()
        .all(|declaration| tsp.matches(declaration).count() == 1)
        || !TSCE_DECLARATIONS
            .iter()
            .all(|declaration| tsce.matches(declaration).count() == 1)
        || !TST_DECLARATIONS
            .iter()
            .all(|declaration| tst.matches(declaration).count() == 1)
        || !PROJECTION_DECLARATIONS
            .iter()
            .all(|declaration| projection.matches(declaration).count() == 1)
    {
        return Err(
            "derived GroupNode category projection is out of sync with its canonical TSP/TSCE/TST fields"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_table_info_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const TSD_DRAWABLE: &str = "message DrawableArchive {";
    const TSD_DRAWABLE_LOCKED: &str = "optional bool locked = 5;";
    const TST_TABLE_INFO: &str = "message TableInfoArchive {\n  required .TSD.DrawableArchive super = 1;\n  required .TSP.Reference tableModel = 2;\n  optional .TSP.Reference editing_state = 3 [deprecated = true];\n  optional .TSP.Reference summary_model = 4;\n  optional .TSP.Reference category_order = 5;\n  optional .TSP.Reference view_column_row_uids = 6;\n  optional .TSP.UUID group_by_uuid = 7;\n  optional .TSP.UUID hidden_states_uuid = 8;\n  optional uint32 formula_coord_space_in_pre40 = 9 [deprecated = true];\n  optional uint32 formula_coord_space = 10;\n  optional .TSCE.CoordMapperArchive pasteboard_coord_mapper = 13;\n  optional .TST.LayoutEngineArchive layout_engine = 14;\n  optional .TSP.Reference pivot_data_model = 15;\n  optional bool is_a_pivot_table = 16;\n  optional .TSP.Reference pivot_order = 17;\n}";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message TableModelReference {\n\
required uint64 identifier = 1;\n\
}\n\
message DrawableArchive {\n\
optional bool locked = 5;\n\
}\n\
message TableInfoArchive {\n\
required .LitchiIwaProjection.DrawableArchive super = 1;\n\
required .LitchiIwaProjection.TableModelReference table_model = 2;\n\
}";

    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let tst = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("TSTTableInfoArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    if tsp.matches(TSP_REFERENCE).count() != 1
        || tsd.matches(TSD_DRAWABLE).count() != 1
        || tsd.matches(TSD_DRAWABLE_LOCKED).count() != 1
        || tst.matches(TST_TABLE_INFO).count() != 1
        || projection_schema != PROJECTION_SCHEMA
        || projection.len() > 1024
        || projection.contains("repeated ")
    {
        return Err(
            "derived Numbers TableInfo projection drifted from TST.TableInfoArchive.super/tableModel, TSD.DrawableArchive.locked, or TSP.Reference.identifier; it may have exceeded its 1 KiB source budget, introduced generated repeated storage, or added production encoding"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_numbers_names_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TN_SHEET_NAME: &str = "required string name = 1;";
    const TN_FORM_SHEET_SUPER: &str = "required .TN.SheetArchive super = 1;";
    const TST_TABLE_MODEL_FIELDS: [&str; 2] = [
        "required string table_id = 1;",
        "required string table_name = 8;",
    ];
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message NumbersSheetArchive {\n\
required string name = 1;\n\
}\n\
message NumbersFormBasedSheetArchive {\n\
required .LitchiIwaProjection.NumbersSheetArchive super = 1;\n\
}\n\
message NumbersTableModelArchive {\n\
required string table_id = 1;\n\
required string table_name = 8;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_numbers_names_generated {",
        "\"/buffa-numbers-names/iwa_numbers_names_buffa_protos.rs\"",
    ];

    let numbers = fs::read_to_string(proto_directory.join("TNArchives.proto"))?;
    let tables = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("TNNumbersNamesArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let lib = fs::read_to_string("src/lib.rs")?;
    if numbers.matches(TN_SHEET_NAME).count() != 1
        || numbers.matches(TN_FORM_SHEET_SUPER).count() != 1
        || !TST_TABLE_MODEL_FIELDS
            .iter()
            .all(|declaration| tables.matches(declaration).count() == 1)
        || projection_schema != PROJECTION_SCHEMA
        || projection.len() > 1024
        || projection.contains("repeated ")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived Numbers names/table-model discovery projection or codec drifted from TN sheet/form or TST table-model fields, exposed an eager/generated owner, exceeded its 1 KiB source budget, introduced generated repeated storage, or added production encoding"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_numbers_sheet_order_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message NumbersSheetReferenceArchive {\n\
required uint64 identifier = 1;\n\
optional int32 deprecated_type = 2;\n\
optional bool deprecated_is_external = 3;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_numbers_sheet_order_generated {",
        "\"/buffa-numbers-sheet-order/iwa_numbers_sheet_order_buffa_protos.rs\"",
    ];
    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let tn = fs::read_to_string(proto_directory.join("TNArchives.proto"))?;
    let tsk = fs::read_to_string(proto_directory.join("TSKArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TNNumbersSheetReferenceArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let lib = fs::read_to_string("src/lib.rs")?;
    if tsp.matches(REFERENCE).count() != 1
        || tn.matches("repeated .TSP.Reference sheets = 1;").count() != 1
        || tn
            .matches("required .TSP.Reference sidebar_order = 5;")
            .count()
            != 1
        || tsk.matches("repeated .TSP.Reference children = 2;").count() != 1
        || tsk.matches("optional .TSP.Reference object = 3;").count() != 1
        || projection_schema != PROJECTION_SCHEMA
        || projection.contains("repeated ")
        || projection.len() > 1024
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err("Numbers sheet-order projection/codec drifted from the exact TN/TSK/TSP reference routes, exposed generated code, introduced repeated storage, or added Prost/production encoding".into());
    }
    Ok(())
}

pub(super) fn enforce_table_header_settings_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TST_FIELDS: [&str; 9] = [
        "required uint32 number_of_rows = 6;",
        "required uint32 number_of_columns = 7;",
        "optional uint32 number_of_header_rows = 9;",
        "optional uint32 number_of_header_columns = 10;",
        "optional uint32 number_of_footer_rows = 11;",
        "optional bool header_rows_frozen = 12;",
        "optional bool header_columns_frozen = 13;",
        "optional bool repeating_header_rows_enabled = 29;",
        "optional bool repeating_header_columns_enabled = 32;",
    ];
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message NumbersTableHeaderSettingsArchive {\n\
required uint32 number_of_rows = 6;\n\
required uint32 number_of_columns = 7;\n\
optional uint32 number_of_header_rows = 9;\n\
optional uint32 number_of_header_columns = 10;\n\
optional uint32 number_of_footer_rows = 11;\n\
optional bool header_rows_frozen = 12;\n\
optional bool header_columns_frozen = 13;\n\
optional bool repeating_header_rows_enabled = 29;\n\
optional bool repeating_header_columns_enabled = 32;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_numbers_table_header_settings_generated {",
        "\"/buffa-numbers-table-header-settings/iwa_numbers_table_header_settings_buffa_protos.rs\"",
    ];

    let tables = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSTTableHeaderSettingsArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let lib = fs::read_to_string("src/lib.rs")?;
    if !TST_FIELDS
        .iter()
        .all(|declaration| tables.matches(declaration).count() == 1)
        || projection_schema != PROJECTION_SCHEMA
        || projection.len() > 1024
        || projection_schema.contains("repeated ")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived Numbers table-header settings projection/codec drifted from TST.TableModelArchive scalar fields, exceeded its 1 KiB source budget, exposed generated code, introduced generated repeated storage, or added production encoding"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_table_title_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const TST_FIELDS: [&str; 5] = [
        "optional bool table_name_enabled = 22;",
        "optional .TSP.Reference table_name_style = 30;",
        "optional double table_name_height = 33;",
        "optional .TSP.Reference table_name_shape_style = 36;",
        "optional bool table_name_border_enabled = 37;",
    ];
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message TableTitleSettingsArchive {\n\
optional bool table_name_enabled = 22;\n\
optional fixed64 table_name_height_bits = 33;\n\
optional bool table_name_border_enabled = 37;\n\
}";
    const SHARED_DECLARATIONS: [&str; 3] = [
        "#[doc(hidden)]\npub mod buffa_numbers_table_title_generated {",
        "\"/buffa-numbers-table-title/iwa_numbers_table_title_buffa_protos.rs\"",
        "pub mod buffa_numbers_sheet_order_generated {",
    ];
    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let canonical = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSTTableTitleSettingsArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let lib = fs::read_to_string("src/lib.rs")?;
    if tsp.matches(TSP_REFERENCE).count() != 1
        || !TST_FIELDS
            .iter()
            .all(|field| canonical.matches(field).count() == 1)
        || projection_schema != PROJECTION_SCHEMA
        || projection.len() > 1024
        || projection_schema.contains("repeated ")
        || !SHARED_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err("Numbers table-title projection/codec drifted from the exact TST/TSP scalar routes, lost its private generated boundary or shared reference lazy view, introduced generated repeated storage, or added Prost/production encoding".into());
    }
    Ok(())
}

pub(super) fn enforce_numbers_table_sort_order_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const SHARED_MARKERS: [&str; 2] = [
        "pub mod buffa_numbers_table_sort_order_generated {",
        "/buffa-numbers-table-sort-order/iwa_numbers_table_sort_order_buffa_protos.rs",
    ];
    let canonical = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSTTableSortOrderArchive.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    if canonical
        .matches("optional .TST.TableSortOrderArchive sort_order = 44;")
        .count()
        != 1
        || canonical.matches("required uint32 index = 1;").count() < 1
        || canonical
            .matches("required .TST.TableSortOrderArchive.SortRuleArchive.Direction direction = 2;")
            .count()
            != 1
        || projection_schema
            != "syntax = \"proto2\";\npackage LitchiIwaNumbersTableSortOrderProjection;\nmessage TableSortOrderArchive {\nrequired int32 type = 1;\n}"
        || projection.len() > 1024
        || projection.contains("repeated ")
        || !SHARED_MARKERS.iter().all(|marker| lib.contains(marker))
    {
        return Err(
            "Numbers table-sort-order projection/codec drifted from TST field 44 or exposed generated repeated storage"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_table_physical_sort_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    let canonical = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    for marker in [
        "repeated .TST.TileRowInfo rowInfos = 5;",
        "message HeaderStorageBucket {",
        "repeated .TST.HeaderStorageBucket.Header headers = 2;",
        "message ColumnRowUIDMapArchive {",
        "repeated .TSP.UUID sorted_row_uids = 4;",
        "repeated uint32 row_index_for_uid = 5;",
        "repeated uint32 row_uid_for_index = 6;",
    ] {
        if canonical.matches(marker).count() != 1 {
            return Err(format!("physical table-sort canonical marker {marker:?} drifted").into());
        }
    }
    if canonical
        .lines()
        .filter(|line| line.trim() == "message Tile {")
        .count()
        != 2
    {
        return Err("physical table-sort canonical Tile declarations drifted".into());
    }
    let projection =
        fs::read_to_string(projection_directory.join("TSTTablePhysicalSortArchive.proto"))?;
    let normalized = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let expected = "syntax = \"proto2\";\npackage LitchiIwaTablePhysicalSortProjection;\nmessage TileArchive {\nrequired uint32 max_column = 1;\nrequired uint32 max_row = 2;\nrequired uint32 num_cells = 3;\nrequired uint32 num_rows = 4;\noptional uint32 storage_version = 6;\noptional bool last_saved_in_bnc = 7;\noptional bool should_use_wide_rows = 8;\n}\nmessage TileRowInfoArchive {\nrequired uint32 tile_row_index = 1;\nrequired uint32 cell_count = 2;\nrequired bytes cell_storage_buffer_pre_bnc = 3;\nrequired bytes cell_offsets_pre_bnc = 4;\noptional uint32 storage_version = 5;\noptional bytes cell_storage_buffer = 6;\noptional bytes cell_offsets = 7;\noptional bool has_wide_offsets = 8;\n}\nmessage HeaderStorageBucketArchive {\nrequired uint32 bucket_hash_function = 1;\n}\nmessage HeaderArchive {\nrequired uint32 index = 1;\nrequired fixed32 size_bits = 2;\nrequired uint32 hiding_state = 3;\nrequired uint32 number_of_cells = 4;\noptional bytes cell_style = 5;\noptional bytes text_style = 6;\n}\nmessage ColumnRowUidMapArchive {\n}\nmessage Uuid {\nrequired uint64 lower = 1;\nrequired uint64 upper = 2;\n}";
    let lib = fs::read_to_string("src/lib.rs")?;
    for marker in [
        "pub mod buffa_table_physical_sort_generated {",
        "/buffa-table-physical-sort/iwa_table_physical_sort_buffa_protos.rs",
    ] {
        if !lib.contains(marker) {
            return Err(format!("physical table-sort codec marker {marker:?} drifted").into());
        }
    }
    if normalized != expected || projection.contains("repeated ") || projection.len() > 4 * 1024 {
        return Err(
            "physical table-sort projection/codec drifted, widened generated storage, or introduced Prost encoding"
                .into(),
        );
    }
    Ok(())
}
