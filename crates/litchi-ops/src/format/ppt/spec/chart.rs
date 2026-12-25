//! Properties of a slide chart and its series.

use super::{Kind, LengthSpec, PropSpec, ShapeSetter, ValueType, length, shape_write_entries};

/// An embedded chart: a Microsoft Graph or Excel chart object
/// shown by an OLE picture frame, read through its MS-OGRAPH chart. The
/// frame keys are the picture's; `chartType` uses the PPTX chart names.
pub(super) const CHART_PROPS: &[PropSpec] = &[
    PropSpec::new("id", ValueType::Int),
    PropSpec::new("name", ValueType::Text),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("chartType", ValueType::Text),
    PropSpec::new("title", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    PropSpec::new("progId", ValueType::Text),
    PropSpec::new("objectId", ValueType::Int),
    PropSpec::new("persistId", ValueType::Int),
    PropSpec::new("seriesCount", ValueType::Int),
    PropSpec::new("zorder", ValueType::Int),
    PropSpec::new("axisMin", ValueType::Number),
    PropSpec::new("axisMax", ValueType::Number),
    PropSpec::new("majorUnit", ValueType::Number),
    PropSpec::new("minorUnit", ValueType::Number),
    PropSpec::new("catTitle", ValueType::Text),
    PropSpec::new("axisTitle", ValueType::Text),
    PropSpec::new("gapWidth", ValueType::Int),
    PropSpec::new("overlap", ValueType::Int),
    PropSpec::new("varyColors", ValueType::Bool),
    PropSpec::new("axisOrientation", ValueType::Text),
    PropSpec::new("gridlines", ValueType::Text),
    PropSpec::new("minorGridlines", ValueType::Text),
    PropSpec::new("categories", ValueType::Text),
];

pub(super) const SERIES_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("valueCount", ValueType::Int),
    PropSpec::new("categoryCount", ValueType::Int),
    PropSpec::new("categories", ValueType::Text),
    PropSpec::new("values", ValueType::Text),
];

pub(in crate::format::ppt) static CHART_FRAME: crate::registry::Table<
    ShapeSetter,
    { CHART_PROPS.len() },
    2,
> = {
    use crate::registry::{Access as WriteAccess, Alias, Table};
    let mut entries = shape_write_entries(CHART_PROPS, Kind::Chart);
    use crate::format::biff_chart::ChartKey::*;
    entries[7].access = WriteAccess::Set(ShapeSetter::Graph(Title));
    let settings = [
        Minimum,
        Maximum,
        Major,
        Minor,
        CatTitle,
        AxisTitle,
        GapWidth,
        Overlap,
        VaryColors,
        Orientation,
        Gridlines,
        MinorGridlines,
    ];
    let mut i = 0;
    while i < settings.len() {
        entries[14 + i].access = WriteAccess::Set(ShapeSetter::Graph(settings[i]));
        i += 1;
    }
    Table::new(
        entries,
        [
            Alias {
                name: "htitle",
                entry: 18,
            },
            Alias {
                name: "vtitle",
                entry: 19,
            },
        ],
    )
};
