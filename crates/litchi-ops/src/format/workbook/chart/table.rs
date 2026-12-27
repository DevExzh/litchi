//! The properties of a worksheet chart: what each key reads and writes.

use std::borrow::Cow;

use crate::format::chart::{self as shared, Role, Summary};
use crate::node::Value;
use crate::node::spec::PropSpec;
use crate::registry::{Access, Constraint, Entry};
use crate::value::ValueType;

const fn write_only(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    spec
}

/// A worksheet chart's readable keys, by index.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ChartKey {
    ChartType,
    Title,
    Legend,
    Categories,
    CatTitle,
    SeriesCount,
}

impl ChartKey {
    const ALL: [Self; 6] = [
        Self::ChartType,
        Self::Title,
        Self::Legend,
        Self::Categories,
        Self::CatTitle,
        Self::SeriesCount,
    ];

    pub(crate) fn at(index: usize) -> Option<Self> {
        Self::ALL.get(index).copied()
    }
}

pub(crate) const NOTE: &str = "Waterfall, funnel, boxWhisker, histogram, pareto, treemap and sunburst support chartFill, plotFill, chartborder, plotborder and title font, size, color and bold. Border readback applies to these extended charts. Other chart settings depend on the family and available axes.";

/// A worksheet chart (`/Sheet1/chart[N]`), read from its chart part.
pub(crate) const CHART_PROPS: &[PropSpec] = &[
    PropSpec::new("chartType", ValueType::Text),
    PropSpec::new("title", ValueType::Text),
    PropSpec::new("legend", ValueType::Text),
    PropSpec::new("categories", ValueType::Text),
    PropSpec::new("catTitle", ValueType::Text),
    PropSpec::new("seriesCount", ValueType::Int),
];

const _: () = assert!(ChartKey::ALL.len() == CHART_PROPS.len());

pub(crate) const SERIES_PROPS: &[PropSpec] = shared::SERIES_PROPS;

/// A chart axis (`/Sheet1/chart[N]/axis[@role=ROLE]`).
pub(crate) use shared::axis::PROPS as AXIS_PROPS;

/// Chart assignments.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum ChartSetter {
    ChartType,
    Title,
    Legend,
    Categories,
    CatTitle,
    Data,
    DataRange,
    Anchor,
    AxisTitle,
    Name,
    X,
    Y,
    Width,
    Height,
    /// A formatting key ([`shared::FORMAT_PROPS`]).
    Format(shared::FormatKey),
    /// `series{N}`, by its zero-based number.
    Numbered(u8),
    /// `series{N}.name`, `.values` or `.color`, by the zero-based number.
    Dotted(u8, shared::SeriesField),
}

const CELL_SPAN: Constraint = Constraint::Int {
    min: 1,
    max: 16_384,
};
const CELL_ORIGIN: Constraint = Constraint::Int {
    min: 0,
    max: 1_048_575,
};

const fn entry(
    spec: PropSpec,
    access: Access<ChartSetter>,
    constraint: Constraint,
    clear: bool,
) -> Entry<ChartSetter> {
    Entry {
        spec,
        access,
        constraint,
        clear,
    }
}

const CHART_BASE_COUNT: usize = 15;
/// The position of `axisTitle` in the table.
#[cfg(feature = "xlsb")]
const AXIS_TITLE: usize = 8;
const CHART_FORMAT_START: usize = CHART_BASE_COUNT;
const CHART_NUMBERED_START: usize = CHART_FORMAT_START + shared::FORMAT_PROPS.len();
const CHART_DOTTED_START: usize = CHART_NUMBERED_START + shared::NUMBERED_SERIES_PROPS.len();
const CHART_WRITE_COUNT: usize = CHART_DOTTED_START + shared::DOTTED_SERIES_PROPS.len();
const _: () = assert!(
    CHART_WRITE_COUNT <= shared::MAX_TABLE,
    "chart adds track assignments in an Assigned set"
);

const fn chart_entries() -> [Entry<ChartSetter>; CHART_WRITE_COUNT] {
    let base: [Entry<ChartSetter>; CHART_BASE_COUNT] = [
        entry(
            CHART_PROPS[0],
            Access::SetAndAdd(ChartSetter::ChartType),
            Constraint::None,
            false,
        ),
        entry(
            CHART_PROPS[1],
            Access::SetAndAdd(ChartSetter::Title),
            Constraint::None,
            true,
        ),
        entry(
            CHART_PROPS[2],
            Access::SetAndAdd(ChartSetter::Legend),
            Constraint::None,
            false,
        ),
        entry(
            CHART_PROPS[3],
            Access::SetAndAdd(ChartSetter::Categories),
            Constraint::NotEmpty,
            false,
        ),
        entry(
            CHART_PROPS[4],
            Access::SetAndAdd(ChartSetter::CatTitle),
            Constraint::None,
            true,
        ),
        Entry::read(CHART_PROPS[5]),
        entry(
            write_only("data", ValueType::Text),
            Access::SetAndAdd(ChartSetter::Data),
            Constraint::NotEmpty,
            false,
        ),
        entry(
            write_only("dataRange", ValueType::Text),
            Access::Add(ChartSetter::DataRange),
            Constraint::NotEmpty,
            false,
        ),
        entry(
            write_only("axisTitle", ValueType::Text),
            Access::SetAndAdd(ChartSetter::AxisTitle),
            Constraint::None,
            true,
        ),
        entry(
            write_only("name", ValueType::Text),
            Access::Add(ChartSetter::Name),
            Constraint::None,
            false,
        ),
        entry(
            PropSpec::new("x", ValueType::Int),
            Access::SetAndAdd(ChartSetter::X),
            CELL_ORIGIN,
            false,
        ),
        entry(
            PropSpec::new("y", ValueType::Int),
            Access::SetAndAdd(ChartSetter::Y),
            CELL_ORIGIN,
            false,
        ),
        entry(
            PropSpec::new("width", ValueType::Int),
            Access::SetAndAdd(ChartSetter::Width),
            CELL_SPAN,
            false,
        ),
        entry(
            PropSpec::new("height", ValueType::Int),
            Access::SetAndAdd(ChartSetter::Height),
            Constraint::Int {
                min: 1,
                max: 1_048_576,
            },
            false,
        ),
        entry(
            write_only("anchor", ValueType::Text),
            Access::SetAndAdd(ChartSetter::Anchor),
            Constraint::NotEmpty,
            false,
        ),
    ];
    let mut entries = [base[0]; CHART_WRITE_COUNT];
    let mut index = 0;
    while index < CHART_BASE_COUNT {
        entries[index] = base[index];
        index += 1;
    }
    let mut format = 0;
    while format < shared::FORMAT_PROPS.len() {
        let (key, mut spec) = shared::FORMAT_PROPS[format];
        use shared::formatting::Field;
        if matches!(
            key,
            shared::FormatKey::Formatting(Field::ChartBorder | Field::PlotBorder)
        ) {
            spec.access.get = true;
        }
        entries[CHART_FORMAT_START + format] = entry(
            spec,
            Access::SetAndAdd(ChartSetter::Format(key)),
            Constraint::None,
            false,
        );
        format += 1;
    }
    let mut number = 0;
    while number < shared::NUMBERED_SERIES_PROPS.len() {
        entries[CHART_NUMBERED_START + number] = entry(
            shared::NUMBERED_SERIES_PROPS[number],
            Access::SetAndAdd(ChartSetter::Numbered(number as u8)),
            Constraint::NotEmpty,
            false,
        );
        number += 1;
    }
    let mut dotted = 0;
    while dotted < shared::DOTTED_SERIES_PROPS.len() {
        let field = shared::SERIES_FIELDS[dotted % 3];
        let setter = ChartSetter::Dotted((dotted / 3) as u8, field);
        entries[CHART_DOTTED_START + dotted] = entry(
            shared::DOTTED_SERIES_PROPS[dotted],
            // A series' name, values and color are also settable on the
            // chart (OfficeCLI's chart-level `set`).
            Access::SetAndAdd(setter),
            Constraint::NotEmpty,
            false,
        );
        dotted += 1;
    }
    entries
}

/// The chart property table of a workbook form.
pub(crate) type Table = shared::ChartTable<ChartSetter, CHART_WRITE_COUNT, 10>;

#[cfg(feature = "xlsx")]
pub(crate) static CHART_WRITE_TABLE: Table =
    shared::chart_table(chart_entries(), &[], CHART_FORMAT_START);

#[cfg(feature = "xlsx")]
pub(crate) const CHART_CAPABILITY_PROPS: &[PropSpec] = &CHART_WRITE_TABLE.props;

#[cfg(feature = "xlsx")]
pub(crate) const SERIES_CAPABILITY_PROPS: &[PropSpec] = SERIES_PROPS;

#[cfg(feature = "xlsx")]
pub(crate) use shared::axis::PROPS as AXIS_CAPABILITY_PROPS;

/// The position of a formatting key in the table.
#[cfg(feature = "xlsb")]
const fn format_entry(name: &str) -> usize {
    let mut index = 0;
    while index < shared::FORMAT_PROPS.len() {
        if shared::FORMAT_PROPS[index]
            .1
            .name
            .eq_ignore_ascii_case(name)
        {
            return CHART_FORMAT_START + index;
        }
        index += 1;
    }
    panic!("a registered chart formatting key")
}

/// The table of a binary workbook. It reads the value axis title from the
/// chart, and `null` clears the legend and the bounds of the value axis.
#[cfg(feature = "xlsb")]
pub(crate) const fn binary_table() -> Table {
    let mut entries = chart_entries();
    entries[AXIS_TITLE].spec.access.get = true;
    entries[2].clear = true;
    entries[format_entry("axisMin")].clear = true;
    entries[format_entry("axisMax")].clear = true;
    shared::chart_table(entries, &[], CHART_FORMAT_START)
}

/// The value of [`binary_table`]'s entry at `index`. The value axis is read
/// from the chart itself, so charts without an authored form print it too.
#[cfg(feature = "xlsb")]
pub(crate) fn binary_value<'a>(
    summary: &Summary,
    part: &'a super::plot::Part,
    cells: Option<[u32; 4]>,
    index: usize,
) -> Option<Value<'a>> {
    let axis = || summary.axis(Role::Value);
    if index == AXIS_TITLE {
        return axis()?
            .title
            .clone()
            .map(|title| Value::Text(Cow::Owned(title)));
    }
    let format = index
        .checked_sub(CHART_FORMAT_START)
        .and_then(|index| shared::FORMAT_PROPS.get(index));
    match format.map(|(key, _)| *key) {
        Some(shared::FormatKey::AxisMin) => axis()?.min.and_then(Value::number),
        Some(shared::FormatKey::AxisMax) => axis()?.max.and_then(Value::number),
        Some(shared::FormatKey::MajorUnit) => part.axis(axis()?.id, 7),
        _ => chart_value_at(summary, cells, index),
    }
}

/// The value of the chart write table's entry at `index`: a chart key, the
/// anchor's cell geometry, or a formatting key read back from the chart.
pub(crate) fn chart_value_at(
    summary: &Summary,
    cells: Option<[u32; 4]>,
    index: usize,
) -> Option<Value<'static>> {
    if let Some(key) = ChartKey::at(index) {
        return chart_value(summary, key);
    }
    match index {
        10..=13 => {
            let cells = cells?;
            Some(Value::Int(i64::from(cells[index - 10])))
        },
        _ => {
            let format = index.checked_sub(CHART_FORMAT_START)?;
            let (key, _) = shared::FORMAT_PROPS.get(format)?;
            summary.format(*key)
        },
    }
}

/// The value of a chart node's key.
pub(crate) fn chart_value(summary: &Summary, key: ChartKey) -> Option<Value<'static>> {
    match key {
        ChartKey::ChartType => summary
            .chart_type()
            .map(|name| Value::Text(Cow::Owned(name))),
        ChartKey::Title => summary
            .title
            .clone()
            .map(|title| Value::Text(Cow::Owned(title))),
        ChartKey::Legend => Some(Value::Text(Cow::Borrowed(shared::legend_name(
            summary.legend,
        )))),
        ChartKey::Categories => summary
            .categories()
            .map(|categories| Value::Text(Cow::Owned(categories.join(",")))),
        ChartKey::CatTitle => summary
            .axis(Role::Category)
            .and_then(|axis| axis.title.clone())
            .map(|title| Value::Text(Cow::Owned(title))),
        ChartKey::SeriesCount => Some(Value::Int(
            i64::try_from(summary.series.len()).unwrap_or(i64::MAX),
        )),
    }
}
