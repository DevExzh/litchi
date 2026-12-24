//! Property tables for existing Excel charts and their axes.

use super::{Access, BOOL, ChartKey, INT, NUMBER, PropSpec, TEXT, Table, alias, entry, read};

pub(crate) static AXIS_TABLE: Table<ChartKey, 12, 0> = Table::new(
    [
        entry(read("role", TEXT), Access::ReadOnly),
        entry(read("min", NUMBER), Access::Set(ChartKey::Minimum)),
        entry(read("max", NUMBER), Access::Set(ChartKey::Maximum)),
        entry(read("majorUnit", NUMBER), Access::Set(ChartKey::Major)),
        entry(read("minorUnit", NUMBER), Access::Set(ChartKey::Minor)),
        entry(read("title", TEXT), Access::Set(ChartKey::Title)),
        entry(read("axisMin", NUMBER), Access::ReadOnly),
        entry(read("axisMax", NUMBER), Access::ReadOnly),
        entry(read("axisTitle", TEXT), Access::ReadOnly),
        entry(
            read("axisOrientation", TEXT),
            Access::Set(ChartKey::Orientation),
        ),
        entry(
            read("majorGridlines", BOOL),
            Access::Set(ChartKey::Gridlines),
        ),
        entry(
            read("minorGridlines", BOOL),
            Access::Set(ChartKey::MinorGridlines),
        ),
    ],
    [],
);
pub(in super::super) static AXIS: &[PropSpec] = &AXIS_TABLE.readable();

pub(crate) static CHART_TABLE: Table<ChartKey, 15, 2> = Table::new(
    [
        entry(read("chartType", TEXT), Access::ReadOnly),
        entry(read("title", TEXT), Access::Set(ChartKey::Title)),
        entry(read("seriesCount", INT), Access::ReadOnly),
        entry(read("axisMin", NUMBER), Access::Set(ChartKey::Minimum)),
        entry(read("axisMax", NUMBER), Access::Set(ChartKey::Maximum)),
        entry(read("majorUnit", NUMBER), Access::Set(ChartKey::Major)),
        entry(read("minorUnit", NUMBER), Access::Set(ChartKey::Minor)),
        entry(read("catTitle", TEXT), Access::Set(ChartKey::CatTitle)),
        entry(read("axisTitle", TEXT), Access::Set(ChartKey::AxisTitle)),
        entry(read("gapWidth", INT), Access::Set(ChartKey::GapWidth)),
        entry(read("overlap", INT), Access::Set(ChartKey::Overlap)),
        entry(read("varyColors", BOOL), Access::Set(ChartKey::VaryColors)),
        entry(
            read("axisOrientation", TEXT),
            Access::Set(ChartKey::Orientation),
        ),
        entry(read("gridlines", TEXT), Access::Set(ChartKey::Gridlines)),
        entry(
            read("minorGridlines", TEXT),
            Access::Set(ChartKey::MinorGridlines),
        ),
    ],
    [alias("htitle", 7), alias("vtitle", 8)],
);
pub(in super::super) static CHART: &[PropSpec] = &CHART_TABLE.readable();
