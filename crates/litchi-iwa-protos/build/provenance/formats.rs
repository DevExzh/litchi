use std::{error::Error, fs, path::Path};

use super::proto::proto_message_block;

pub(super) fn enforce_numbers_table_cell_pop_up_menu_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const PRIVATE_MODULE_MARKERS: [&str; 2] = [
        "pub mod buffa_numbers_table_cell_pop_up_menu_generated {",
        "/buffa-numbers-table-cell-pop-up-menu/iwa_numbers_table_cell_pop_up_menu_buffa_protos.rs",
    ];
    const PROJECTION_MARKERS: [&str; 17] = [
        "message CellValueArchive {",
        "required int32 cell_value_type = 1;",
        "optional bytes string_value = 5;",
        "message StringCellValueArchive {",
        "required string value = 1;",
        "required bytes format = 2;",
        "message CellSpecArchive {",
        "required uint32 interaction_type = 1;",
        "optional bytes chooser_control_popup_model = 6;",
        "optional bool chooser_control_start_w_first = 7;",
        "optional bool category_summary_should_display_label = 8;",
        "message FormatStructArchive {",
        "optional uint32 format_type = 1;",
        "optional uint32 decimal_places = 2;",
        "optional uint32 negative_style = 4;",
        "optional bool show_thousands_separator = 5;",
        "syntax = \"proto2\";",
    ];
    let tst = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let tsce = fs::read_to_string(proto_directory.join("TSCEArchives.proto"))?;
    let tsk = fs::read_to_string(proto_directory.join("TSKArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSTTableCellPopUpMenuArchive.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    let canonical = [
        "message PopUpMenuModel {",
        "repeated .TST.PopUpMenuModel.CellValue item = 1 [deprecated = true];",
        "repeated .TSCE.CellValueArchive tsce_item = 2;",
        "message CellSpecArchive {",
        "optional .TSP.Reference chooser_control_popup_model = 6;",
        "optional bool chooser_control_start_w_first = 7;",
        "message StringCellValueArchive {",
        "required string value = 1;",
    ];
    let tsce_string = proto_message_block(&tsce, "StringCellValueArchive").unwrap_or("");
    if !canonical
        .iter()
        .all(|marker| tst.matches(marker).count() + tsce.matches(marker).count() == 1)
        || tsce_string
            .matches("required .TSK.FormatStructArchive format = 2;")
            .count()
            != 1
        || !PROJECTION_MARKERS
            .iter()
            .all(|marker| projection.matches(marker).count() == 1)
        || [
            "optional uint32 format_type = 1;",
            "optional uint32 decimal_places = 2;",
            "optional uint32 negative_style = 4;",
            "optional bool show_thousands_separator = 5;",
        ]
        .iter()
        .any(|field| tsk.matches(field).count() != 1)
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || !PRIVATE_MODULE_MARKERS
            .iter()
            .all(|marker| lib.matches(marker).count() == 1)
    {
        return Err(
            "Numbers table-cell popup projection/codec drifted from the strict TST/TSCE route, exposed repeated generated storage, or introduced production encoding".into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_numbers_table_cell_custom_format_codec_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const PROJECTION_MARKERS: [&str; 12] = [
        "syntax = \"proto2\";",
        "package LitchiIwaNumbersTableCellCustomFormatProjection;",
        "message UuidArchive {",
        "message FormatStructArchive {",
        "optional uint32 format_type = 1;",
        "optional string custom_format_string = 18;",
        "message Condition {",
        "message CustomFormatArchive {",
        "repeated bytes conditions = 4;",
        "message CustomFormatListArchive {",
        "repeated bytes uuids = 1;",
        "repeated bytes custom_formats = 2;",
    ];
    let tn = fs::read_to_string(proto_directory.join("TNArchives.proto"))?;
    let tst = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let tsk = fs::read_to_string(proto_directory.join("TSKArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSTTableCellCustomFormatArchive.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    if !PROJECTION_MARKERS
        .iter()
        .all(|marker| projection.matches(marker).count() == 1)
        || tn
            .matches("optional .TSP.Reference custom_format_list = 9;")
            .count()
            != 1
        || tst.matches("CUSTOM_FORMAT = 6;").count() != 1
        || tsk.matches("message FormatStructArchive {").count() != 1
        || tsk.matches("message CustomFormatArchive {").count() != 1
        || tsk.matches("message CustomFormatListArchive {").count() != 1
        || tsk.matches("repeated .TSP.UUID uuids = 1;").count() != 1
        || tsk
            .matches("repeated .TSK.CustomFormatArchive custom_formats = 2;")
            .count()
            != 1
        || projection.len() > 3 * 1024
        || projection.contains("import ")
        || lib
            .matches("pub mod buffa_numbers_table_cell_custom_format_generated {")
            .count()
            != 1
    {
        return Err(
            "Numbers table-cell Custom projection/codec drifted from TSK custom archives, exposed generated storage, or introduced production encoding".into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_numbers_table_cell_text_format_codec_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const PROJECTION_MARKERS: [&str; 5] = [
        "syntax = \"proto2\";",
        "package LitchiIwaNumbersTableCellTextFormatProjection;",
        "message FormatStructArchive {",
        "optional uint32 format_type = 1;",
        "}",
    ];
    let tsk = fs::read_to_string(proto_directory.join("TSKArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSTTableCellTextFormatArchive.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    if !PROJECTION_MARKERS
        .iter()
        .all(|marker| projection.matches(marker).count() >= 1)
        || tsk.matches("message FormatStructArchive {").count() != 1
        || tsk.matches("optional uint32 format_type = 1;").count() != 1
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || projection.contains("import ")
        || lib
            .matches("pub mod buffa_numbers_table_cell_text_format_generated {")
            .count()
            != 1
    {
        return Err(
            "Numbers table-cell Text projection/codec drifted from TSK.FormatStructArchive, exposed generated storage, or introduced production encoding".into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_numbers_table_cell_date_time_format_codec_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const PROJECTION_MARKERS: [&str; 6] = [
        "syntax = \"proto2\";",
        "package LitchiIwaNumbersTableCellDateTimeFormatProjection;",
        "message FormatStructArchive {",
        "optional uint32 format_type = 1;",
        "optional string date_time_format = 14;",
        "}",
    ];
    let tsk = fs::read_to_string(proto_directory.join("TSKArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSTTableCellDateTimeFormatArchive.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    if !PROJECTION_MARKERS
        .iter()
        .all(|marker| projection.matches(marker).count() >= 1)
        || tsk.matches("message FormatStructArchive {").count() != 1
        || tsk.matches("optional uint32 format_type = 1;").count() != 1
        || tsk
            .matches("optional string date_time_format = 14;")
            .count()
            != 1
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || projection.contains("import ")
        || lib
            .matches("pub mod buffa_numbers_table_cell_date_time_format_generated {")
            .count()
            != 1
    {
        return Err(
            "Numbers table-cell DateTime projection/codec drifted from TSK.FormatStructArchive, exposed generated storage, or introduced production encoding".into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_numbers_table_cell_duration_format_codec_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    // Keep the public Duration seam tied to the shared popup-menu wire core.
    // These markers intentionally cover declarations rather than line order:
    // moving helpers or adding comments must not weaken the provenance check,
    // while renaming or replacing one of the family-specific invariants must
    // fail the build before a generated view is forced.
    const PROJECTION_MARKERS: [&str; 9] = [
        "syntax = \"proto2\";",
        "package LitchiIwaNumbersTableCellDurationFormatProjection;",
        "message FormatStructArchive {",
        "optional uint32 format_type = 1;",
        "optional uint32 duration_style = 7;",
        "optional uint32 duration_unit_largest = 15;",
        "optional uint32 duration_unit_smallest = 16;",
        "optional bool use_automatic_duration_units = 40;",
        "}",
    ];
    let tsk = fs::read_to_string(proto_directory.join("TSKArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSTTableCellDurationFormatArchive.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    if !PROJECTION_MARKERS
        .iter()
        .all(|marker| projection.matches(marker).count() == 1)
        || tsk.matches("message FormatStructArchive {").count() != 1
        || tsk.matches("optional uint32 format_type = 1;").count() != 1
        || tsk.matches("optional uint32 duration_style = 7;").count() != 1
        || tsk
            .matches("optional uint32 duration_unit_largest = 15;")
            .count()
            != 1
        || tsk
            .matches("optional uint32 duration_unit_smallest = 16;")
            .count()
            != 1
        || tsk
            .matches("optional bool use_automatic_duration_units = 40;")
            .count()
            != 1
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || projection.contains("import ")
        || lib
            .matches("pub mod buffa_numbers_table_cell_duration_format_generated {")
            .count()
            != 1
    {
        return Err(
            "Numbers table-cell Duration projection/codec drifted from TSK.FormatStructArchive, exposed generated storage, or introduced production encoding".into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_numbers_table_cell_control_codec_provenance(
    proto_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    let tst = fs::read_to_string(proto_directory.join("TSTArchives.proto"))?;
    let tsk = fs::read_to_string(proto_directory.join("TSKArchives.proto"))?;
    const CELL_SPEC_FIELDS: [&str; 3] = [
        "optional double range_control_min = 3;",
        "optional double range_control_max = 4;",
        "optional double range_control_inc = 5;",
    ];
    const FORMAT_FIELDS: [&str; 6] = [
        "optional double control_minimum = 21;",
        "optional double control_maximum = 22;",
        "optional double control_increment = 23;",
        "optional uint32 control_format_type = 24;",
        "optional uint32 slider_orientation = 25;",
        "optional uint32 slider_position = 26;",
    ];
    if !CELL_SPEC_FIELDS
        .iter()
        .all(|field| tst.matches(field).count() == 1)
        || !FORMAT_FIELDS
            .iter()
            .all(|field| tsk.matches(field).count() == 1)
    {
        return Err(
            "Numbers control-cell codec drifted from the strict CellSpec/FormatStruct route or introduced generated/encoding ownership".into(),
        );
    }
    Ok(())
}
