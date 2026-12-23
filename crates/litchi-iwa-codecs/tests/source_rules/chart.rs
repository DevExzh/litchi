//! Check the field routing and encoding restrictions for chart codecs.

use super::projections::check_codec;

#[test]
fn arrangement_routing_and_encoding() {
    check_codec(
        "chart/arrangement",
        &[
            "const CHART_DRAWABLE_SUPER_FIELD: u32 = 1;",
            "const DRAWABLE_LOCKED_FIELD: u32 = 5;",
            "const DRAWABLE_ASPECT_RATIO_LOCKED_FIELD: u32 = 7;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
            "pub struct ChartArrangementSnapshot<'source>",
            "pub struct ChartArrangementWrite",
            "pub fn decode_chart_arrangement<'source>(",
            "pub fn decode_chart_arrangement_with_report<'source>(",
            "pub fn prepare_chart_arrangement_rewrite<'source>(",
            "fn preflight_chart_arrangement<'source>(",
            "pub fn rewrite_chart_arrangement(",
            "decode_lazy_view(source)",
        ],
        &["prost", "try_encode", ".encode(", "IWorkPackage"],
    );
}

#[test]
fn data_routing_and_encoding() {
    check_codec(
        "chart/data",
        &[
            "pub fn decode_modern<'source>(",
            "pub fn decode_modern_with_report<'source>(",
            "pub fn decode_grid<'source>(",
            "pub fn decode_grid_with_report<'source>(",
        ],
        &["IWorkPackage", "try_encode"],
    );
}

#[test]
fn metadata_routing_and_encoding() {
    check_codec(
        "chart/metadata",
        &[
            "pub const MODERN_CHART_DRAWABLE_MESSAGE_TYPE: u32 = 5021;",
            "pub const LEGACY_CHART_INFO_MESSAGE_TYPE: u32 = 5000;",
            "pub const CHART_NON_STYLE_MESSAGE_TYPE: u32 = 5023;",
            "pub struct ChartMetadataSnapshot<'source>",
            "pub fn decode_modern<'source>(",
            "pub fn decode_modern_with_report<'source>(",
            "pub fn decode_legacy<'source>(",
            "pub fn decode_legacy_with_report<'source>(",
            "fn preflight_modern<'source>(",
            "fn preflight_legacy<'source>(",
        ],
        &["prost", "try_encode", ".encode(", "IWorkPackage"],
    );
}

#[test]
fn axis_title_routing_and_encoding() {
    check_codec(
        "chart/axis_title",
        &[
            "const CHART_AXIS_CATEGORY_VISIBLE_FIELD: u32 = 13;",
            "const CHART_AXIS_VALUE_VISIBLE_FIELD: u32 = 14;",
            "const CHART_AXIS_CATEGORY_TEXT_FIELD: u32 = 15;",
            "const CHART_AXIS_VALUE_TEXT_FIELD: u32 = 16;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
            "pub fn decode_axis_titles<'source>(",
            "pub fn decode_axis_titles_with_report<'source>(",
            "pub fn prepare_axis_title_rewrite<'source, 'title>(",
            "fn preflight_axis_titles<'source>(",
            "fn next_strict_field<",
            "fn require_canonical_bool(",
            "pub fn rewrite_axis_title<'source, 'title>(",
            "pub fn visible_title(self, kind: AxisTitleKind)",
        ],
        &[
            "prost",
            "try_encode",
            ".encode(",
            "chart_graph",
            "IWorkPackage",
        ],
    );
}

#[test]
fn axis_value_settings_routing_and_encoding() {
    check_codec(
        "chart/axis_value_settings",
        &[
            "const CHART_AXIS_VALUE_DECADES_FIELD: u32 = 4;",
            "const CHART_AXIS_VALUE_MAJOR_STEPS_FIELD: u32 = 5;",
            "const CHART_AXIS_VALUE_MINOR_STEPS_FIELD: u32 = 6;",
            "const CHART_AXIS_VALUE_SCALE_FIELD: u32 = 8;",
            "const CHART_AXIS_VALUE_MAXIMUM_FIELD: u32 = 17;",
            "const CHART_AXIS_VALUE_MINIMUM_FIELD: u32 = 18;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
            "pub fn decode_axis_value_settings<'source>(",
            "pub fn decode_axis_value_settings_with_report<'source>(",
            "pub fn prepare_axis_value_settings_rewrite<'source>(",
            "fn preflight_axis_value_settings(",
            "fn next_strict_field<",
            "fn require_canonical_i32(",
            "fn require_canonical_f64(",
            "decode_view(source)",
            "pub fn rewrite_axis_value_settings(",
            "pub struct AxisValueSettingsSnapshot<'source>",
        ],
        &[
            "prost",
            "decode_lazy_view",
            "try_encode",
            ".encode(",
            "chart_graph",
            "IWorkPackage",
        ],
    );
}

#[test]
fn caption_routing_and_encoding() {
    check_codec(
        "chart/caption",
        &[
            "const CHART_DRAWABLE_SUPER_FIELD: u32 = 1;",
            "const DRAWABLE_CAPTION_FIELD: u32 = 11;",
            "const REFERENCE_IDENTIFIER_FIELD: u32 = 1;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
            "pub fn decode_chart_caption(",
            "fn preflight_chart_caption(",
            "fn next_strict_field<",
        ],
        &["prost", "try_encode", ".encode("],
    );
}

#[test]
fn legend_routing_and_encoding() {
    check_codec(
        "chart/legend",
        &[
            "const CHART_LEGEND_VISIBLE_FIELD: u32 = 20;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
            "pub fn decode_chart_legend_visibility<'source>(",
            "pub fn decode_chart_legend_visibility_with_report<'source>(",
            "pub fn prepare_chart_legend_visibility_rewrite<'source>(",
            "fn preflight_chart_legend<'source>(",
            "fn next_strict_field(",
            "fn require_canonical_bool(",
            "pub fn rewrite_chart_legend_visibility(",
            "pub struct ChartLegendVisibilitySnapshot<'source>",
            "decode_lazy_view(source)",
            "pub struct RewriteExecutionRequirements",
        ],
        &[
            "prost",
            "try_encode",
            ".encode(",
            "chart_graph",
            "IWorkPackage",
        ],
    );
}

#[test]
fn title_routing_and_encoding() {
    check_codec(
        "chart/title",
        &[
            "const CHART_TITLE_VISIBLE_FIELD: u32 = 21;",
            "const CHART_TITLE_TEXT_FIELD: u32 = 23;",
            "const MAX_RECURSION_LIMIT: u32 = 64;",
            "pub fn decode_chart_title<'source>(",
            "pub fn decode_chart_title_with_report<'source>(",
            "fn preflight_chart_title<'source>(",
            "fn next_strict_field<",
            "fn require_canonical_bool(",
        ],
        &[
            "prost",
            "try_encode",
            ".encode(",
            "chart_graph",
            "IWorkPackage",
        ],
    );
}
