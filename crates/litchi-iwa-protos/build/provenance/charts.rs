use std::{error::Error, fs, path::Path};

pub(super) fn enforce_keynote_chart_caption_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const TSCH_DRAWABLE: &str = "message ChartDrawableArchive {\n  optional .TSD.DrawableArchive super = 1;\n  extensions 10000 to 536870911;\n}";
    const TSD_CAPTION: &str = "optional .TSP.Reference caption = 11;";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message Reference {\n\
required uint64 identifier = 1;\n\
}\n\
message DrawableArchive {\n\
optional .LitchiIwaProjection.Reference caption = 11;\n\
}\n\
message ChartDrawableArchive {\n\
optional .LitchiIwaProjection.DrawableArchive super = 1;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_keynote_chart_caption_generated {",
        "\"/buffa-keynote-chart-caption/iwa_keynote_chart_caption_buffa_protos.rs\"",
    ];
    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let tsch = fs::read_to_string(proto_directory.join("TSCHArchives.proto"))?;
    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSCHChartCaptionArchive.proto"))?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let lib = fs::read_to_string("src/lib.rs")?;
    if tsp.matches(TSP_REFERENCE).count() != 1
        || tsch.matches(TSCH_DRAWABLE).count() != 1
        || tsd.matches(TSD_CAPTION).count() != 1
        || normalize(&projection) != normalize(PROJECTION_SCHEMA)
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || projection.contains("message ChartArchive")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived Keynote chart-caption projection drifted from canonical TSCH/TSD/TSP fields or lost its hidden module"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_chart_title_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSCH_NON_STYLE_FIELDS: [&str; 3] = [
        "message ChartNonStyleArchive {",
        "optional bool tschchartinfodefaultshowtitle = 21;",
        "optional string tschchartinfodefaulttitle = 23;",
    ];
    const TSCH_NON_STYLE_EXTENSION: &str =
        "optional .TSCH.Generated.ChartNonStyleArchive current = 10000;";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message ChartTitleArchive {\n\
optional bool tschchartinfodefaultshowtitle = 21;\n\
optional string tschchartinfodefaulttitle = 23;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_keynote_chart_title_generated {",
        "\"/buffa-keynote-chart-title/iwa_keynote_chart_title_buffa_protos.rs\"",
    ];

    let tsch = fs::read_to_string(proto_directory.join("TSCHArchives.GEN.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("TSCHChartTitleArchive.proto"))?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let expected_projection = normalize(PROJECTION_SCHEMA);
    let lib = fs::read_to_string("src/lib.rs")?;
    if !TSCH_NON_STYLE_FIELDS
        .iter()
        .all(|declaration| tsch.matches(declaration).count() == 1)
        || tsch.matches(TSCH_NON_STYLE_EXTENSION).count() != 1
        || normalize(&projection) != expected_projection
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived Keynote chart-title projection drifted from TSCH.Generated.ChartNonStyleArchive fields 21/23 or lost its hidden module"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_chart_legend_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSCH_NON_STYLE_FIELDS: [&str; 3] = [
        "message ChartNonStyleArchive {",
        "optional bool tschchartinfodefaultshowlegend = 20;",
        "extend .TSCH.ChartNonStyleArchive {",
    ];
    const TSCH_NON_STYLE_EXTENSION: &str =
        "optional .TSCH.Generated.ChartNonStyleArchive current = 10000;";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message ChartLegendArchive {\n\
optional bool tschchartinfodefaultshowlegend = 20;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_keynote_chart_legend_generated {",
        "/buffa-keynote-chart-legend/iwa_keynote_chart_legend_buffa_protos.rs",
    ];

    let tsch = fs::read_to_string(proto_directory.join("TSCHArchives.GEN.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("TSCHChartLegendArchive.proto"))?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let lib = fs::read_to_string("src/lib.rs")?;
    if !TSCH_NON_STYLE_FIELDS
        .iter()
        .all(|declaration| tsch.matches(declaration).count() == 1)
        || tsch.matches(TSCH_NON_STYLE_EXTENSION).count() != 1
        || normalize(&projection) != normalize(PROJECTION_SCHEMA)
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived Keynote chart-legend projection drifted from TSCH.Generated.ChartNonStyleArchive field 20 or lost its hidden module"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_chart_arrangement_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSCH_FIELDS: [&str; 2] = [
        "message ChartDrawableArchive {",
        "optional .TSD.DrawableArchive super = 1;",
    ];
    const TSD_FIELDS: [&str; 3] = [
        "message DrawableArchive {",
        "optional bool locked = 5;",
        "optional bool aspect_ratio_locked = 7;",
    ];
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message DrawableArchive {\n\
optional bool locked = 5;\n\
optional bool aspect_ratio_locked = 7;\n\
}\n\
message ChartDrawableArchive {\n\
optional .LitchiIwaProjection.DrawableArchive super = 1;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_chart_arrangement_generated {",
        "/buffa-chart-arrangement/iwa_chart_arrangement_buffa_protos.rs",
    ];

    let tsch = fs::read_to_string(proto_directory.join("TSCHArchives.proto"))?;
    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSCHChartArrangementArchive.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    if !TSCH_FIELDS
        .iter()
        .all(|declaration| tsch.matches(declaration).count() == 1)
        || !TSD_FIELDS
            .iter()
            .all(|declaration| tsd.matches(declaration).count() == 1)
        || normalize(&projection) != normalize(PROJECTION_SCHEMA)
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived chart-arrangement projection drifted from TSCH.ChartDrawableArchive.super and TSD.DrawableArchive fields 5/7 or lost its hidden module".into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_chart_metadata_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const PROJECTION_SCHEMA: &str =
        include_str!("../../src/buffa-projections/TSCHChartMetadataArchive.proto");
    const REQUIRED_SOURCE_MARKERS: [&str; 24] = [
        "message ChartDrawableArchive {",
        "optional .TSCH.ChartArchive unity = 10000;",
        "message ChartArchive {",
        "optional .TSCH.ChartType chart_type = 1;",
        "optional bool contains_default_data = 6;",
        "optional .TSCH.ChartGridArchive grid = 7;",
        "optional .TSP.Reference chart_non_style = 10;",
        "message ChartGridArchive {",
        "repeated string row_name = 1;",
        "repeated string column_name = 2;",
        "repeated .TSCH.GridRow grid_row = 3;",
        "message ChartInfoArchive {",
        "required .TSCH.PreUFF.ChartModelArchive chart_model = 2;",
        "required .TSCH.ChartType chart_type = 4;",
        "optional .TSP.Reference non_style = 14;",
        "message ChartModelArchive {",
        "required .TSP.Reference grid = 2;",
        "optional .TSCH.PreUFF.ChartGridArchive inline_grid = 5;",
        "message ChartGridArchive {",
        "required int32 direction = 1;",
        "repeated .TSCH.PreUFF.ChartGridArchive.ValueRow value_row = 4;",
        "required bool dirty = 6;",
        "optional int32 deprecated_type = 2;",
        "optional bool deprecated_is_external = 3;",
    ];
    // TSPMessages.proto contains several identifier fields.  Keep this
    // provenance check scoped to the actual Reference declaration instead of
    // accepting an unrelated message that happens to use field 1.
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const SHARED_MODULE_MARKERS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_chart_metadata_generated {",
        "/buffa-chart-metadata/iwa_chart_metadata_buffa_protos.rs",
    ];

    let modern = fs::read_to_string(proto_directory.join("TSCHArchives.proto"))?;
    let modern_generated = fs::read_to_string(proto_directory.join("TSCHArchives.GEN.proto"))?;
    let common = fs::read_to_string(proto_directory.join("TSCHArchives.Common.proto"))?;
    let legacy = fs::read_to_string(proto_directory.join("TSCHPreUFFArchives.proto"))?;
    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSCHChartMetadataArchive.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;

    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let source_has = |source: &str, marker: &str| source.contains(marker);
    let source_has_all = REQUIRED_SOURCE_MARKERS.iter().all(|marker| {
        source_has(&modern, marker)
            || source_has(&modern_generated, marker)
            || source_has(&common, marker)
            || source_has(&legacy, marker)
            || source_has(&tsp, marker)
    });
    let schema_matches = normalize(&projection) == normalize(PROJECTION_SCHEMA);
    if !source_has_all
        || tsp.matches(TSP_REFERENCE).count() != 1
        || !schema_matches
        || projection.len() > 8 * 1024
        || !SHARED_MODULE_MARKERS
            .iter()
            .all(|marker| lib.matches(marker).count() == 1)
    {
        return Err(
            "derived chart-metadata projection drifted from canonical TSCH modern/legacy chart messages or lost its hidden module".into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_chart_data_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const PROJECTION_SCHEMA: &str =
        include_str!("../../src/buffa-projections/TSCHChartDataArchive.proto");
    const SOURCE_MARKERS: [&str; 13] = [
        "message ChartDrawableArchive {",
        "optional .TSCH.ChartArchive unity = 10000;",
        "message ChartArchive {",
        "optional .TSCH.ChartGridArchive grid = 7;",
        "message ChartGridArchive {",
        "repeated string row_name = 1;",
        "repeated string column_name = 2;",
        "repeated .TSCH.GridRow grid_row = 3;",
        "message GridValue {",
        "optional double numeric_value = 1;",
        "optional double date_value_1_0 = 2;",
        "optional double duration_value = 3;",
        "optional double date_value = 4;",
    ];
    const SHARED_MODULE_MARKERS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_chart_data_generated {",
        "/buffa-chart-data/iwa_chart_data_buffa_protos.rs",
    ];
    let modern = fs::read_to_string(proto_directory.join("TSCHArchives.proto"))?;
    let modern_generated = fs::read_to_string(proto_directory.join("TSCHArchives.GEN.proto"))?;
    let common = fs::read_to_string(proto_directory.join("TSCHArchives.Common.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("TSCHChartDataArchive.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let source_has = |marker: &str| {
        modern.contains(marker) || modern_generated.contains(marker) || common.contains(marker)
    };
    if !SOURCE_MARKERS.iter().all(|marker| source_has(marker))
        || normalize(&projection) != normalize(PROJECTION_SCHEMA)
        || projection.len() > 4 * 1024
        || !SHARED_MODULE_MARKERS
            .iter()
            .all(|marker| lib.matches(marker).count() == 1)
    {
        return Err(
            "derived chart-data projection drifted from the canonical modern chart grid or lost its hidden module"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_chart_axis_title_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSCH_NON_STYLE_FIELDS: [&str; 5] = [
        "message ChartAxisNonStyleArchive {",
        "optional bool tschchartaxiscategoryshowtitle = 13;",
        "optional bool tschchartaxisvalueshowtitle = 14;",
        "optional string tschchartaxiscategorytitle = 15;",
        "optional string tschchartaxisvaluetitle = 16;",
    ];
    const TSCH_NON_STYLE_EXTENSION: &str =
        "optional .TSCH.Generated.ChartAxisNonStyleArchive current = 10000;";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message ChartAxisTitleArchive {\n\
optional bool tschchartaxiscategoryshowtitle = 13;\n\
optional bool tschchartaxisvalueshowtitle = 14;\n\
optional string tschchartaxiscategorytitle = 15;\n\
optional string tschchartaxisvaluetitle = 16;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_keynote_chart_axis_title_generated {",
        "/buffa-keynote-chart-axis-title/iwa_keynote_chart_axis_title_buffa_protos.rs",
    ];

    let tsch = fs::read_to_string(proto_directory.join("TSCHArchives.GEN.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSCHChartAxisTitleArchive.proto"))?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let expected_projection = normalize(PROJECTION_SCHEMA);
    let lib = fs::read_to_string("src/lib.rs")?;
    if !TSCH_NON_STYLE_FIELDS
        .iter()
        .all(|declaration| tsch.matches(declaration).count() == 1)
        || tsch.matches(TSCH_NON_STYLE_EXTENSION).count() != 1
        || normalize(&projection) != expected_projection
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived Keynote chart-axis-title projection drifted from TSCH.Generated.ChartAxisNonStyleArchive fields 13-16 or lost its hidden module"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_chart_axis_value_settings_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSCH_NON_STYLE_FIELDS: [&str; 8] = [
        "message ChartAxisNonStyleArchive {",
        "optional int32 tschchartaxisvaluenumberofdecades = 4;",
        "optional int32 tschchartaxisvaluenumberofmajorgridlines = 5;",
        "optional int32 tschchartaxisvaluenumberofminorgridlines = 6;",
        "optional int32 tschchartaxisvaluescale = 8;",
        "optional .TSCH.ChartsNSNumberDoubleArchive tschchartaxisdefaultusermax = 17;",
        "optional .TSCH.ChartsNSNumberDoubleArchive tschchartaxisdefaultusermin = 18;",
        "extend .TSCH.ChartAxisNonStyleArchive {",
    ];
    const TSCH_NUMBER_FIELD: &str =
        "message ChartsNSNumberDoubleArchive {\n  optional double number_archive = 1;";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message ChartAxisValueSettingsArchive {\n\
optional int32 tschchartaxisvaluenumberofdecades = 4;\n\
optional int32 tschchartaxisvaluenumberofmajorgridlines = 5;\n\
optional int32 tschchartaxisvaluenumberofminorgridlines = 6;\n\
optional int32 tschchartaxisvaluescale = 8;\n\
optional ChartsNsNumberDoubleArchive tschchartaxisdefaultusermax = 17;\n\
optional ChartsNsNumberDoubleArchive tschchartaxisdefaultusermin = 18;\n\
}\n\
message ChartsNsNumberDoubleArchive {\n\
optional double number_archive = 1;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_keynote_chart_axis_value_settings_generated {",
        "/buffa-keynote-chart-axis-value-settings/iwa_keynote_chart_axis_value_settings_buffa_protos.rs",
    ];

    let tsch = fs::read_to_string(proto_directory.join("TSCHArchives.GEN.proto"))?;
    let tsch_common = fs::read_to_string(proto_directory.join("TSCHArchives.Common.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSCHChartAxisValueSettingsArchive.proto"))?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let expected_projection = normalize(PROJECTION_SCHEMA);
    let lib = fs::read_to_string("src/lib.rs")?;
    if !TSCH_NON_STYLE_FIELDS
        .iter()
        .all(|declaration| tsch.matches(declaration).count() == 1)
        || tsch_common.matches(TSCH_NUMBER_FIELD).count() != 1
        || normalize(&projection) != expected_projection
        || projection.len() > 3 * 1024
        || projection.contains("repeated ")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
                "derived Keynote chart value-axis settings projection drifted from TSCH.Generated.ChartAxisNonStyleArchive fields 4-8/17-18 or lost its hidden module"
                .into(),
        );
    }
    Ok(())
}
