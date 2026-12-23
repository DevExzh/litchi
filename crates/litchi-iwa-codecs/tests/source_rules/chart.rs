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
