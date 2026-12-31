//! Shared chart operations for DOCX, PPTX, XLSX and XLSB.
//!
//! The chart model, writer, reader and source-preserving editor live in
//! `litchi-drawingml` ([`litchi_drawingml::chart`]); each host leaf places
//! the part (`litchi_pptx::opened::Edit::add_chart`,
//! `litchi_xlsx::chart::edit`). The adapters share the following types and conventions.
//!
//! - OfficeCLI's chart vocabulary: `chartType` names (`column`,
//!   `stackedBar`, `pie3d`, ...), `legend` positions, the `data` series
//!   grammar (`Name:1,2,3;Other:4,5,6`) and comma lists;
//! - [`AddProps`], the admitted values of a chart `add`;
//! - [`Summary`], the read projection of a chart part that the node views
//!   of a chart, its series and its axes print;
//! - [`ChartEdit`], the admitted values of a chart, series or axis `set`,
//!   applied through the source-preserving chart editor.
//!
//! XLSX and XLSB share these through `format::workbook::chart`.
//! ODS shares the input values of a new chart.
#![cfg_attr(
    not(any(feature = "pptx", feature = "xlsx", feature = "docx", feature = "xlsb")),
    allow(
        dead_code,
        reason = "ODS shares the inputs of a new chart. Chart editing serves the OOXML hosts."
    )
)]

mod admission;
#[cfg(any(feature = "docx", feature = "pptx"))]
pub(crate) use admission::unsupported_categories;
#[cfg(all(test, feature = "docx", feature = "pptx", feature = "xlsx"))]
mod admission_tests;
pub(crate) mod axis;
#[cfg(all(test, feature = "xlsx"))]
mod compatibility_tests;
pub(crate) mod defaults;
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsb"))]
mod differences;
#[cfg(any(feature = "docx", feature = "pptx"))]
pub(crate) mod dump;
mod extended;
pub(super) mod formatting;
#[cfg(any(feature = "docx", feature = "pptx"))]
pub(super) mod input;
pub(crate) mod layout;
mod plot;
mod points;
mod preset;
mod reference;
mod rules;
mod series;
#[cfg(all(test, feature = "docx", feature = "pptx", feature = "xlsx"))]
mod type_changes;
use litchi_drawingml::chart::authoring::{
    Appearance, Bins, Grouping, Kind, Labels, Line, ParentLabels, QuartileMethod, Series, Spec,
    Variant,
};
use litchi_drawingml::chart::data::TitleText;
use litchi_drawingml::chart::edit::formatting::Formatting;
use litchi_drawingml::chart::edit::{ReferenceLine, SeriesFormat};
use litchi_drawingml::chart::plot_area::TypeGroup;
use litchi_drawingml::chart::reader::Header;
use litchi_drawingml::chart::types::{AxisType, LegendPosition};
use litchi_drawingml::chart::types::{DataLabelPosition, MarkerStyle, RadarStyle, ScatterStyle};
use litchi_drawingml::chart::{Axis, Chart};
use litchi_drawingml::color::{Argb, Rgb};
use litchi_drawingml::line::PresetDash;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) use series::RangeCache;
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
pub(crate) use series::series_kind;
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
pub(crate) use {formatting::NOTE, series::SERIES_PROPS};

use crate::error::{Code, Error, Result};
use crate::node::spec::PropSpec;
use crate::value::{Scalar, ValueType};

/// The longest `data`, `categories` or `values` text the adapters admit.
pub(crate) const MAX_DATA_BYTES: usize = 4 * 1024 * 1024;

#[cold]
#[inline(never)]
fn invalid(message: &'static str, property: &'static str) -> Error {
    Error::new(Code::InvalidValue, message).with_property_wire(property)
}

/// A series value given as a cell range: the key is supported, the
/// reference form is not authored yet.
#[cold]
fn range_refused(property: &'static str) -> Error {
    Error::new(
        Code::UnsupportedCapability,
        "a series bound to a cell range is not authored yet",
    )
    .with_property_wire(property)
    .with_suggestion("give the values inline (1,2,3), or bind a worksheet range with dataRange")
}

/// The OfficeCLI `chartType` name of a variant: the family, prefixed by
/// `stacked`/`percentStacked` and suffixed by `3d` (`stackedColumn3d`).
pub(crate) fn variant_name(variant: Variant) -> String {
    let family = match variant.kind {
        Kind::Column => "column",
        Kind::Bar => "bar",
        Kind::Line => "line",
        Kind::Pie => "pie",
        Kind::Doughnut => "doughnut",
        Kind::Area => "area",
        Kind::Scatter => "scatter",
        Kind::Bubble => "bubble",
        Kind::Radar => "radar",
        Kind::Stock => "stock",
        Kind::Combo => "combo",
        Kind::Waterfall => "waterfall",
        Kind::Funnel => "funnel",
        Kind::Treemap => "treemap",
        Kind::Sunburst => "sunburst",
        Kind::Histogram => "histogram",
        Kind::Pareto => "pareto",
        Kind::BoxWhisker => "boxWhisker",
    };
    let mut name = match variant.grouping {
        Grouping::Standard => family.to_owned(),
        Grouping::Stacked => format!("stacked{}{}", family[..1].to_uppercase(), &family[1..]),
        Grouping::PercentStacked => {
            format!(
                "percentStacked{}{}",
                family[..1].to_uppercase(),
                &family[1..]
            )
        },
    };
    if variant.three_d {
        name.push_str("3d");
    }
    name
}

/// Parse an OfficeCLI `chartType` name: a family (`column`, `col`, `bar`,
/// `line`, `pie`, `doughnut`/`donut`, `area`, `scatter`/`xy`, `bubble`,
/// `radar`/`spider`, `stock`/`ohlc`, `combo`, or an extended family:
/// `waterfall`/`wf`, `funnel`, `treemap`, `sunburst`, `histogram`,
/// `pareto`, `boxWhisker`) with an optional `stacked` or
/// `percentStacked` modifier (either side) and an optional `3d` suffix,
/// case-insensitively.
pub(crate) fn parse_variant(text: &str) -> Result<Variant> {
    let mut key: String = text
        .trim()
        .chars()
        .filter(|character| !matches!(character, '_' | '-' | ' '))
        .flat_map(char::to_lowercase)
        .collect();
    let three_d = key.contains("3d");
    key = key.replace("3d", "");
    let grouping = if key.contains("percentstacked") || key.contains("pstacked") {
        Grouping::PercentStacked
    } else if key.contains("stacked") {
        Grouping::Stacked
    } else {
        Grouping::Standard
    };
    let key = key
        .replace("percentstacked", "")
        .replace("pstacked", "")
        .replace("stacked", "");
    let kind = match key.as_str() {
        "column" | "col" => Kind::Column,
        "bar" => Kind::Bar,
        "line" => Kind::Line,
        "pie" => Kind::Pie,
        "doughnut" | "donut" => Kind::Doughnut,
        "area" => Kind::Area,
        "scatter" | "xy" => Kind::Scatter,
        "bubble" => Kind::Bubble,
        "radar" | "spider" => Kind::Radar,
        "stock" | "ohlc" => Kind::Stock,
        "combo" => Kind::Combo,
        "waterfall" | "wf" => Kind::Waterfall,
        "funnel" => Kind::Funnel,
        "treemap" => Kind::Treemap,
        "sunburst" => Kind::Sunburst,
        "histogram" => Kind::Histogram,
        "pareto" => Kind::Pareto,
        "boxwhisker" | "box" => Kind::BoxWhisker,
        "pieofpie" | "barofpie" => {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "this chart type is not authored yet",
            )
            .with_property_wire("chartType")
            .with_suggestion(
                "use column, bar, line, pie, doughnut, area, scatter, bubble, radar, stock, combo or an extended type",
            ));
        },
        _ => {
            return Err(invalid("unknown chart type", "chartType").with_suggestion(
                "use column, bar, line, pie, doughnut, area, scatter, bubble, radar or stock, \
                 with an optional stacked/percentStacked prefix and 3d suffix",
            ));
        },
    };
    let variant = Variant::new(kind)
        .with_grouping(grouping)
        .with_three_d(three_d);
    if !variant.is_valid() {
        return Err(invalid(
            "the chart family has no such stacked or 3D form",
            "chartType",
        ));
    }
    Ok(variant)
}

/// The OfficeCLI `legend` value of a legend position (`none` when hidden).
pub(crate) const fn legend_name(position: Option<LegendPosition>) -> &'static str {
    match position {
        None => "none",
        Some(LegendPosition::Bottom) => "bottom",
        Some(LegendPosition::Top) => "top",
        Some(LegendPosition::Left) => "left",
        Some(LegendPosition::Right) => "right",
        Some(LegendPosition::TopRight) => "topRight",
    }
}

/// Parse an OfficeCLI `legend` value: a position (`top`/`t`, `bottom`/`b`,
/// `left`/`l`, `right`/`r`, `topRight`/`tr`), `true` (bottom), or
/// `false`/`none`/`hidden` (no legend).
pub(crate) fn parse_legend(text: &str) -> Result<Option<LegendPosition>> {
    Ok(Some(match text.trim().to_ascii_lowercase().as_str() {
        "true" | "bottom" | "b" | "show" => LegendPosition::Bottom,
        "top" | "t" => LegendPosition::Top,
        "left" | "l" => LegendPosition::Left,
        "right" | "r" => LegendPosition::Right,
        "topright" | "tr" => LegendPosition::TopRight,
        "false" | "none" | "hidden" | "hide" | "off" => return Ok(None),
        _ => {
            return Err(invalid("unknown legend position", "legend")
                .with_suggestion("use top, bottom, left, right, topRight, true or none"));
        },
    }))
}

fn bounded<'t>(text: &'t str, property: &'static str) -> Result<&'t str> {
    if text.len() > MAX_DATA_BYTES {
        return Err(
            Error::new(Code::InvalidValue, "the chart data text is too long")
                .with_property_wire(property),
        );
    }
    if text.contains('\0') {
        return Err(invalid("chart text cannot contain NUL", property));
    }
    Ok(text)
}

/// Split a comma list (`categories`), trimming each item.
pub(crate) fn parse_list(text: &str, property: &'static str) -> Result<Vec<String>> {
    let text = bounded(text, property)?;
    if text.trim().is_empty() {
        return Err(invalid("the list is empty", property));
    }
    Ok(text.split(',').map(|item| item.trim().to_owned()).collect())
}

/// Parse a comma list of finite numbers (`values`).
pub(crate) fn parse_values(text: &str, property: &'static str) -> Result<Vec<f64>> {
    let text = bounded(text, property)?;
    text.split(',')
        .map(|item| {
            crate::value::parse_number(item.trim())
                .ok()
                .filter(|value| value.is_finite())
                .ok_or_else(|| invalid("a chart value is not a finite number", property))
        })
        .collect()
}

/// Parse OfficeCLI's `data` grammar: series separated by `;`, each
/// `Name:v1,v2,...` (the last `:` splits the name). Without `;`, a list
/// whose every comma item holds a `:` is one single-value series per item
/// (`Q1:40,Q2:55`).
pub(crate) fn parse_data(text: &str) -> Result<Vec<Series>> {
    let text = bounded(text, "data")?;
    let parts: Vec<&str> = if text.contains(';') {
        text.split(';')
            .filter(|part| !part.trim().is_empty())
            .collect()
    } else {
        let items: Vec<&str> = text.split(',').filter(|part| !part.is_empty()).collect();
        if items.len() > 1 && items.iter().all(|item| item.contains(':')) {
            items
        } else {
            vec![text]
        }
    };
    let mut series = Vec::with_capacity(parts.len());
    for (index, part) in parts.into_iter().enumerate() {
        let (name, values) = match part.rsplit_once(':') {
            Some((name, values)) => (name.trim().to_owned(), values),
            None => (format!("Series {}", index + 1), part),
        };
        if values.trim().is_empty() {
            return Err(invalid("a series has no values", "data")
                .with_suggestion("write data as Name:1,2,3;Other:4,5,6"));
        }
        series.push(Series::new(name, parse_values(values, "data")?));
    }
    if series.is_empty() {
        return Err(invalid("data names no series", "data")
            .with_suggestion("write data as Name:1,2,3;Other:4,5,6"));
    }
    Ok(series)
}

/// The chart formatting keys: written by `add`, rewritten by a `set` that
/// rebuilds an authored chart, and read back from the chart part where
/// the spec carries them.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum FormatKey {
    Formatting(formatting::Field),
    Axis(axis::Key),
    Colors,
    DataLabels,
    LabelPos,
    VaryColors,
    GapWidth,
    Overlap,
    HoleSize,
    FirstSliceAngle,
    ScatterStyle,
    RadarStyle,
    Smooth,
    Explosion,
    LegendOverlay,
    AutoTitleDeleted,
    AxisMin,
    AxisMax,
    MajorUnit,
    Gridlines,
    MinorGridlines,
    ComboTypes,
    ComboSplit,
    Marker,
    MarkerSize,
    ShowMarkers,
    LineWidth,
    View3d,
    IncreaseColor,
    DecreaseColor,
    TotalColor,
    BinCount,
    BinSize,
    IntervalClosed,
    OverflowBin,
    UnderflowBin,
    QuartileMethod,
    ParentLabelLayout,
    Preset,
    ReferenceLine,
    ColorRule,
    Series(u8),
    Detail(u8),
    SecondaryAxis,
}

const fn write_only(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    spec
}

const fn read_write(name: &'static str, ty: ValueType) -> PropSpec {
    PropSpec::new(name, ty)
}

const SERIES_KEYS: usize = 9;
const SERIES_AND_AXIS: [(FormatKey, PropSpec); 31] = [
    (
        FormatKey::Series(0),
        read_write("markerColor", ValueType::Text),
    ),
    (
        FormatKey::Series(1),
        read_write("showMarker", ValueType::Bool),
    ),
    (
        FormatKey::Series(2),
        write_only("lineDash", ValueType::Text),
    ),
    (
        FormatKey::Series(3),
        write_only("invertIfNeg", ValueType::Bool),
    ),
    (FormatKey::Series(4), write_only("errBars", ValueType::Text)),
    (
        FormatKey::Series(5),
        read_write("trendline", ValueType::Text),
    ),
    (
        FormatKey::Series(6),
        write_only("seriesOutline", ValueType::Text),
    ),
    (
        FormatKey::Series(7),
        write_only("seriesShadow", ValueType::Text),
    ),
    (
        FormatKey::Series(8),
        write_only("transparency", ValueType::Number),
    ),
    (
        FormatKey::Axis(axis::Key::CatAxisVisible),
        PropSpec::new("catAxisVisible", ValueType::Bool),
    ),
    (
        FormatKey::Axis(axis::Key::ValAxisVisible),
        PropSpec::new("valAxisVisible", ValueType::Bool),
    ),
    (
        FormatKey::Axis(axis::Key::AxisVisible),
        write_only("axisVisible", ValueType::Bool),
    ),
    (
        FormatKey::Axis(axis::Key::AxisLine),
        write_only("axisLine", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::CatAxisLine),
        write_only("catAxisLine", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::ValAxisLine),
        write_only("valAxisLine", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::AxisPosition),
        write_only("axisPosition", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::MajorTickMark),
        PropSpec::new("majorTickMark", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::MinorTickMark),
        PropSpec::new("minorTickMark", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::TickLabelPos),
        PropSpec::new("tickLabelPos", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::Crosses),
        PropSpec::new("crosses", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::CrossesAt),
        PropSpec::new("crossesAt", ValueType::Number),
    ),
    (
        FormatKey::Axis(axis::Key::CrossBetween),
        PropSpec::new("crossBetween", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::MinorUnit),
        PropSpec::new("minorUnit", ValueType::Number),
    ),
    (
        FormatKey::Axis(axis::Key::LogBase),
        PropSpec::new("logBase", ValueType::Number),
    ),
    (
        FormatKey::Axis(axis::Key::AxisFont),
        PropSpec::new("axisFont", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::AxisNumFmt),
        PropSpec::new("axisNumFmt", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::AxisOrientation),
        PropSpec::new("axisOrientation", ValueType::Text),
    ),
    (
        FormatKey::Axis(axis::Key::LabelRotation),
        PropSpec::new("labelRotation", ValueType::Number),
    ),
    (
        FormatKey::Axis(axis::Key::LabelOffset),
        PropSpec::new("labelOffset", ValueType::Number),
    ),
    (
        FormatKey::Axis(axis::Key::TickLabelSkip),
        PropSpec::new("tickLabelSkip", ValueType::Number),
    ),
    (
        FormatKey::Axis(axis::Key::DispUnits),
        PropSpec::new("dispUnits", ValueType::Text),
    ),
];

const TEXT_START: usize = SERIES_AND_AXIS.len() + CORE_FORMATS.len();

/// The series, axis and text keys in one list, without the authoring options.
const fn extra(i: usize) -> (FormatKey, PropSpec) {
    FORMAT_PROPS[if i < SERIES_KEYS {
        i
    } else {
        i + CORE_FORMATS.len()
    }]
}

/// Resolve aliases at compile time against the complete host table.
const fn alias<S>(
    entries: &[crate::registry::Entry<S>],
    name: &'static str,
    target: &str,
) -> crate::registry::Alias {
    let mut entry = 0;
    while entry < entries.len() {
        if entries[entry].spec.name.eq_ignore_ascii_case(target) {
            return crate::registry::Alias { name, entry };
        }
        entry += 1;
    }
    panic!("missing chart alias target")
}

pub(crate) const fn chart_table<S: Copy + 'static, const N: usize, const A: usize>(
    mut entries: [crate::registry::Entry<S>; N],
    host: &[(&'static str, &str)],
    format_start: usize,
) -> ChartTable<S, N, A> {
    let shared = [
        ("type", "chartType"),
        ("htitle", "catTitle"),
        ("vtitle", "axisTitle"),
        ("marker.color", "markerColor"),
        ("dash", "lineDash"),
        ("invertifnegative", "invertIfNeg"),
        ("errorbars", "errBars"),
        ("series.outline", "seriesOutline"),
        ("series.shadow", "seriesShadow"),
        ("secondary", "secondaryAxis"),
    ];
    assert!(A == host.len() + shared.len());
    let mut aliases = [alias(&entries, shared[0].0, shared[0].1); A];
    let mut i = 1;
    while i < A {
        let (name, key) = if i < shared.len() {
            shared[i]
        } else {
            host[i - shared.len()]
        };
        aliases[i] = alias(&entries, name, key);
        i += 1;
    }
    entries[format_start + TEXT_START + formatting::Field::PlotTarget as usize].access =
        crate::registry::Access::ReadOnly;
    entries[format_start + COLOR_RULE_INDEX].clear = true;
    let props = crate::registry::Table::new(entries, aliases).readable();
    let mut setters = [None; N];
    let mut order = axis::order::<N>(&props);
    let mut count = 0;
    let mut i = 0;
    while i < N {
        use crate::registry::Access;
        setters[i] = match entries[i].access {
            Access::Add(v) | Access::Set(v) | Access::SetAndAdd(v) => Some(v),
            Access::ReadOnly => None,
            Access::Gap(_) => panic!("chart table contains a pending setter"),
        };
        if order[i] < format_start || order[i] >= format_start + FORMAT_PROPS.len() {
            order[count] = order[i];
            count += 1;
        }
        i += 1;
    }
    ChartTable {
        props,
        setters,
        order,
        aliases,
        format_start,
    }
}

/// A chart's capability view and setters share the same property metadata.
/// Each host indexes only its own fields. Formatting uses one common index.
pub(crate) struct ChartTable<S, const N: usize, const A: usize> {
    pub(crate) props: [PropSpec; N],
    setters: [Option<S>; N],
    order: [usize; N],
    aliases: [crate::registry::Alias; A],
    format_start: usize,
}

use formatting::extra_alias;

pub(crate) static CHART_ALIASES: &[crate::registry::PropAlias] = &[
    crate::registry::PropAlias {
        alias: "conditionalcolor",
        name: rules::KEY,
    },
    crate::registry::PropAlias {
        alias: "refline",
        name: reference::KEY,
    },
    crate::registry::PropAlias {
        alias: "targetline",
        name: reference::KEY,
    },
];

fn format_index(key: &str) -> Option<usize> {
    let key = if preset::is_key(key) {
        "preset"
    } else if let Some(alias) = CHART_ALIASES
        .iter()
        .find(|a| key.eq_ignore_ascii_case(a.alias))
    {
        alias.name
    } else {
        key
    };
    const ORDER: [usize; FORMAT_PROPS.len()] = {
        let mut names = [""; FORMAT_PROPS.len()];
        let mut i = 0;
        while i < names.len() {
            names[i] = FORMAT_PROPS[i].1.name;
            i += 1;
        }
        crate::registry::sorted(names)
    };
    ORDER
        .binary_search_by(|&i| crate::registry::compare(FORMAT_PROPS[i].1.name, key).cmp(&0))
        .ok()
        .map(|i| ORDER[i])
        .or_else(|| extra_alias(key).map(|i| CORE_FORMATS.len() + i))
}

impl<S: Copy, const N: usize, const A: usize> ChartTable<S, N, A> {
    pub(crate) fn lookup(&self, key: &str) -> Option<(usize, crate::registry::Entry<S>)> {
        use crate::registry::{Access, Entry};
        let i = axis::lookup(&self.props, &self.order[..N - FORMAT_PROPS.len()], key)
            .or_else(|| format_index(key).map(|i| self.format_start + i))
            .or_else(|| {
                self.aliases
                    .iter()
                    .find(|a| a.name.eq_ignore_ascii_case(key))
                    .map(|a| a.entry)
            })?;
        let spec = self.props[i];
        let access = match self.setters[i] {
            None => Access::ReadOnly,
            Some(v) if spec.access.add && spec.access.set => Access::SetAndAdd(v),
            Some(v) if spec.access.add => Access::Add(v),
            Some(v) => Access::Set(v),
        };
        Some((
            i,
            Entry {
                spec,
                access,
                constraint: spec.admission.constraint,
                clear: spec.admission.clear,
            },
        ))
    }

    pub(crate) fn resolve(&self, key: &str) -> Result<(usize, crate::registry::Entry<S>)> {
        self.lookup(key)
            .ok_or_else(|| unknown_chart_property(key, &self.props, &self.aliases))
    }
}

#[cold]
fn unknown_chart_property(
    key: &str,
    props: &[PropSpec],
    aliases: &[crate::registry::Alias],
) -> Error {
    let error = Error::new(
        Code::UnsupportedProperty,
        "the element has no such property",
    );
    let candidates = props
        .iter()
        .map(|p| (p.name, p.name))
        .chain(aliases.iter().map(|a| (a.name, props[a.entry].name)));
    match crate::value::suggest::nearest_keyed(key, candidates) {
        Some(name) => error.with_suggestion(format!("did you mean '{name}'?")),
        None => error,
    }
}

/// The formatting keys with their value types, OfficeCLI's spellings.
const CORE_FORMATS: &[(FormatKey, PropSpec)] = &[
    (
        FormatKey::SecondaryAxis,
        write_only("secondaryAxis", ValueType::Text),
    ),
    (FormatKey::Colors, read_write("colors", ValueType::Text)),
    (
        FormatKey::DataLabels,
        read_write("dataLabels", ValueType::Text),
    ),
    (FormatKey::LabelPos, read_write("labelPos", ValueType::Text)),
    (
        FormatKey::VaryColors,
        read_write("varyColors", ValueType::Bool),
    ),
    (FormatKey::GapWidth, read_write("gapWidth", ValueType::Int)),
    (FormatKey::Overlap, read_write("overlap", ValueType::Int)),
    (FormatKey::HoleSize, read_write("holeSize", ValueType::Int)),
    (
        FormatKey::FirstSliceAngle,
        read_write("firstSliceAngle", ValueType::Int),
    ),
    (
        FormatKey::ScatterStyle,
        read_write("scatterStyle", ValueType::Text),
    ),
    (
        FormatKey::RadarStyle,
        read_write("radarStyle", ValueType::Text),
    ),
    (FormatKey::Smooth, read_write("smooth", ValueType::Bool)),
    (
        FormatKey::Explosion,
        read_write("explosion", ValueType::Int),
    ),
    (
        FormatKey::LegendOverlay,
        read_write("legend.overlay", ValueType::Bool),
    ),
    (
        FormatKey::AutoTitleDeleted,
        read_write("autoTitleDeleted", ValueType::Bool),
    ),
    (FormatKey::AxisMin, read_write("axisMin", ValueType::Number)),
    (FormatKey::AxisMax, read_write("axisMax", ValueType::Number)),
    (
        FormatKey::MajorUnit,
        read_write("majorUnit", ValueType::Number),
    ),
    (
        FormatKey::Gridlines,
        read_write("gridlines", ValueType::Text),
    ),
    (
        FormatKey::MinorGridlines,
        read_write("minorGridlines", ValueType::Text),
    ),
    (
        FormatKey::ComboTypes,
        read_write("comboTypes", ValueType::Text),
    ),
    (
        FormatKey::ComboSplit,
        write_only("comboSplit", ValueType::Int),
    ),
    (FormatKey::Marker, read_write("marker", ValueType::Text)),
    (
        FormatKey::MarkerSize,
        read_write("markerSize", ValueType::Int),
    ),
    (
        FormatKey::ShowMarkers,
        read_write("showMarkers", ValueType::Bool),
    ),
    (
        FormatKey::LineWidth,
        read_write("lineWidth", ValueType::Number),
    ),
    (FormatKey::View3d, read_write("view3d", ValueType::Text)),
    (
        FormatKey::IncreaseColor,
        read_write("increaseColor", ValueType::Text),
    ),
    (
        FormatKey::DecreaseColor,
        read_write("decreaseColor", ValueType::Text),
    ),
    (
        FormatKey::TotalColor,
        read_write("totalColor", ValueType::Text),
    ),
    (FormatKey::BinCount, read_write("binCount", ValueType::Int)),
    (FormatKey::BinSize, read_write("binSize", ValueType::Number)),
    (
        FormatKey::IntervalClosed,
        read_write("intervalClosed", ValueType::Text),
    ),
    (
        FormatKey::OverflowBin,
        read_write("overflowBin", ValueType::Number),
    ),
    (
        FormatKey::UnderflowBin,
        read_write("underflowBin", ValueType::Number),
    ),
    (
        FormatKey::QuartileMethod,
        read_write("quartileMethod", ValueType::Text),
    ),
    (
        FormatKey::ParentLabelLayout,
        read_write("parentLabelLayout", ValueType::Text),
    ),
    (FormatKey::Preset, write_only("preset", ValueType::Text)),
    (
        FormatKey::ReferenceLine,
        read_write(reference::KEY, ValueType::Text),
    ),
];

const DETAIL_START: usize = TEXT_START + formatting::ROWS.len();

const COLOR_RULE_INDEX: usize = DETAIL_START + points::COUNT;

/// Keep the published formatting indices. New axis shortcuts follow the
/// existing series and core options.
pub(crate) static FORMAT_PROPS: [(FormatKey, PropSpec); COLOR_RULE_INDEX + 1] = {
    let mut props = [SERIES_AND_AXIS[0]; COLOR_RULE_INDEX + 1];
    let mut i = 0;
    while i < props.len() {
        props[i] = if i < SERIES_KEYS {
            SERIES_AND_AXIS[i]
        } else if i < SERIES_KEYS + CORE_FORMATS.len() {
            CORE_FORMATS[i - SERIES_KEYS]
        } else if i < TEXT_START {
            SERIES_AND_AXIS[i - CORE_FORMATS.len()]
        } else if i < DETAIL_START {
            formatting::ROWS[i - TEXT_START]
        } else if i < COLOR_RULE_INDEX {
            points::row(i - DETAIL_START)
        } else {
            (
                FormatKey::ColorRule,
                write_only(rules::KEY, ValueType::Text),
            )
        };
        i += 1;
    }
    props
};

/// A set of property-table indices, for duplicate-assignment checks on
/// tables of up to 256 entries without allocating.
#[derive(Default)]
pub(crate) struct Assigned([u64; 4]);

impl Assigned {
    /// Record `index`; `false` when it was already recorded.
    pub(crate) fn insert(&mut self, index: usize) -> bool {
        let (word, bit) = (index / 64, 1_u64 << (index % 64));
        match self.0.get_mut(word) {
            Some(slot) if *slot & bit == 0 => {
                *slot |= bit;
                true
            },
            Some(_) => false,
            None => true,
        }
    }
}

/// The largest chart property table [`Assigned`] tracks.
pub(crate) const MAX_TABLE: usize = 256;

/// The legacy numbered series keys (`series1=Name:1,2,3`).
pub(crate) const NUMBERED_SERIES: [&str; 20] = [
    "series1", "series2", "series3", "series4", "series5", "series6", "series7", "series8",
    "series9", "series10", "series11", "series12", "series13", "series14", "series15", "series16",
    "series17", "series18", "series19", "series20",
];

/// The numbered series keys as write-only add properties.
pub(crate) const NUMBERED_SERIES_PROPS: [PropSpec; 20] = {
    let mut props = [PropSpec::new("series1", ValueType::Text); 20];
    let mut index = 0;
    while index < 20 {
        props[index] = write_only(NUMBERED_SERIES[index], ValueType::Text);
        index += 1;
    }
    props
};

/// The part of one numbered series a dotted key (`series{N}.name`)
/// assigns, OfficeCLI's per-series add keys.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SeriesField {
    /// `series{N}.name`: the series name.
    Name,
    /// `series{N}.values`: the comma list of values.
    Values,
    /// `series{N}.color`: the series fill, `RRGGBB` or `AARRGGBB`.
    Color,
}

/// The fields in the order [`DOTTED_SERIES`] lists them for each number.
pub(crate) const SERIES_FIELDS: [SeriesField; 3] =
    [SeriesField::Name, SeriesField::Values, SeriesField::Color];

macro_rules! dotted_series {
    ($($number:literal),*) => {
        [$(
            concat!("series", $number, ".name"),
            concat!("series", $number, ".values"),
            concat!("series", $number, ".color"),
        )*]
    };
}

/// The dotted numbered series keys, `series1.name`, `series1.values`,
/// `series1.color`, `series2.name`, ... `series20.color`: entry
/// `(N - 1) * 3 + field`, fields in [`SERIES_FIELDS`] order.
pub(crate) const DOTTED_SERIES: [&str; 60] = dotted_series!(
    1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20
);

/// The dotted numbered series keys as write-only properties.
pub(crate) const DOTTED_SERIES_PROPS: [PropSpec; 60] = {
    let mut props = [PropSpec::new("series1.name", ValueType::Text); 60];
    let mut index = 0;
    while index < 60 {
        props[index] = write_only(DOTTED_SERIES[index], ValueType::Text);
        index += 1;
    }
    props
};

/// The dotted key of a series number (one-based) and field.
pub(crate) fn dotted_key(number: usize, field: SeriesField) -> &'static str {
    let offset = match field {
        SeriesField::Name => 0,
        SeriesField::Values => 1,
        SeriesField::Color => 2,
    };
    DOTTED_SERIES[(number - 1) * 3 + offset]
}

/// Whether a series value is a cell range (`Sheet1!B2:B13`, `B2:B13`),
/// OfficeCLI's reference form, rather than a comma list of numbers.
pub(crate) fn is_range_reference(text: &str) -> bool {
    let text = text.trim();
    if text.contains('!') {
        return true;
    }
    let mut cells = text.split(':');
    let cell = |part: Option<&str>| {
        part.is_some_and(|part| {
            let part = part.trim().replace('$', "");
            let letters = part.bytes().take_while(u8::is_ascii_alphabetic).count();
            letters > 0
                && part.len() > letters
                && part.bytes().skip(letters).all(|byte| byte.is_ascii_digit())
        })
    };
    cell(cells.next()) && cell(cells.next()) && cells.next().is_none()
}

/// What the keys of one series number assigned on a chart `add`.
#[derive(Debug, Default)]
pub(crate) struct Numbered {
    /// The one-based series number.
    number: usize,
    /// `series{N}=[Name:]1,2,3`: the name, when the value has one, and
    /// the values.
    legacy: Option<(Option<String>, Vec<f64>)>,
    name: Option<String>,
    values: Option<Vec<f64>>,
    color: Option<Argb>,
}

impl Numbered {
    /// Whether the keys define the series itself (not only its color).
    fn defines(&self) -> bool {
        self.legacy.is_some() || self.name.is_some() || self.values.is_some()
    }

    /// The series the keys define, OfficeCLI's merge: the dotted name, else
    /// the legacy one, else `Series N`; the dotted values, else the legacy
    /// ones. A key that assigns what another already did is refused.
    fn into_series(self) -> Result<Series> {
        let number = self.number;
        let (legacy_name, legacy_values) = match self.legacy {
            Some((name, values)) => (name, Some(values)),
            None => (None, None),
        };
        if self.name.is_some() && legacy_name.is_some() {
            return Err(Error::new(
                Code::InvalidArgument,
                "the series is named by both series{N}=Name:... and series{N}.name",
            )
            .with_property_wire(dotted_key(number, SeriesField::Name))
            .with_suggestion("name it once: drop the name from series{N}= or the .name key"));
        }
        if self.values.is_some() && legacy_values.is_some() {
            return Err(Error::new(
                Code::InvalidArgument,
                "the series values are given by both series{N}= and series{N}.values",
            )
            .with_property_wire(dotted_key(number, SeriesField::Values))
            .with_suggestion("give the values once"));
        }
        let values = self.values.or(legacy_values).ok_or_else(|| {
            Error::new(Code::MissingProperty, "a numbered series has no values")
                .with_property_wire(dotted_key(number, SeriesField::Values))
                .with_suggestion("add series{N}.values=1,2,3")
        })?;
        let name = self
            .name
            .or(legacy_name)
            .unwrap_or_else(|| format!("Series {number}"));
        let series = Series::new(name, values);
        Ok(match self.color {
            Some(color) => series.with_color(color),
            None => series,
        })
    }
}

fn label_position(text: &str) -> Option<DataLabelPosition> {
    Some(match text {
        "outsideend" | "outend" | "outside" => DataLabelPosition::OutsideEnd,
        "insideend" | "inend" | "inside" => DataLabelPosition::InsideEnd,
        "insidebase" | "inbase" | "base" => DataLabelPosition::InsideBase,
        "center" | "ctr" | "centre" => DataLabelPosition::Center,
        "bestfit" | "best" => DataLabelPosition::BestFit,
        "top" | "t" | "above" => DataLabelPosition::Top,
        "bottom" | "b" | "below" => DataLabelPosition::Bottom,
        "left" | "l" => DataLabelPosition::Left,
        "right" | "r" => DataLabelPosition::Right,
        _ => return None,
    })
}

fn marker(text: &str) -> Result<MarkerStyle> {
    Ok(match text.trim().to_ascii_lowercase().as_str() {
        "circle" => MarkerStyle::Circle,
        "dash" => MarkerStyle::Dash,
        "diamond" => MarkerStyle::Diamond,
        "dot" => MarkerStyle::Dot,
        "none" => MarkerStyle::None,
        "plus" => MarkerStyle::Plus,
        "square" => MarkerStyle::Square,
        "star" => MarkerStyle::Star,
        "triangle" => MarkerStyle::Triangle,
        "x" => MarkerStyle::X,
        "auto" => MarkerStyle::Auto,
        _ => return Err(invalid("unknown marker symbol", "marker")),
    })
}

fn rgb(text: &str, property: &'static str) -> Result<Rgb> {
    let color = text.trim().trim_start_matches('#');
    if color.len() == 6 && color.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        color
            .parse()
            .map_err(|_| invalid("a chart color is not RRGGBB", property))
    } else {
        Err(invalid("a chart color is not RRGGBB", property))
    }
}

/// Parse a series color, including alpha in ARGB or CSS RGBA order.
#[cfg_attr(
    not(any(feature = "pptx", feature = "xlsx")),
    allow(dead_code, reason = "DOCX charts have no series or axis nodes yet")
)]
pub(crate) fn parse_color(text: &str, property: &'static str) -> Result<Argb> {
    argb(text, property)
}

/// Bare eight-digit colors use ARGB. A leading `#` selects CSS RGBA.
fn argb(text: &str, property: &'static str) -> Result<Argb> {
    use crate::value::{Base, Color, ColorContext};
    let text = text.trim();
    let hex = text.trim_start_matches('#');
    if matches!(hex.len(), 6 | 8)
        && hex.bytes().all(|b| b.is_ascii_hexdigit())
        && let Ok(color) = Color::parse(text, ColorContext::Drawing)
        && let Base::Rgb(rgba) = color.base()
    {
        let rgb = Rgb::new(rgba.red(), rgba.green(), rgba.blue());
        return Ok(if hex.len() == 8 {
            Argb::with_alpha(rgb, rgba.alpha())
        } else {
            Argb::opaque(rgb)
        });
    }
    Err(invalid("use RRGGBB, AARRGGBB or #RRGGBBAA", property))
}

/// `RRGGBB[:width[:dash]]` gridlines, or `true`/`false`/`none`.
fn gridline(text: &str, property: &'static str) -> Result<Option<Option<Line>>> {
    let text = text.trim();
    match text.to_ascii_lowercase().as_str() {
        "true" | "show" => return Ok(Some(None)),
        "false" | "none" | "hide" => return Ok(None),
        _ => {},
    }
    let mut parts = text.split(':');
    let color = rgb(parts.next().unwrap_or_default(), property)?;
    let width = match parts.next() {
        Some(width) => Some(
            crate::value::parse_number(width.trim())
                .ok()
                .filter(|width| (0.0..=1584.0).contains(width))
                .ok_or_else(|| invalid("a gridline width is not a number of points", property))?,
        ),
        None => None,
    };
    let dash = match parts.next() {
        Some(dash) => Some(
            match dash.trim().to_ascii_lowercase().as_str() {
                "solid" => "solid",
                "dot" => "sysDot",
                "dash" => "dash",
                "longdash" | "lgdash" => "lgDash",
                "dashdot" => "dashDot",
                "sysdash" => "sysDash",
                "sysdot" => "sysDot",
                _ => return Err(invalid("unknown gridline dash", property)),
            }
            .parse::<PresetDash>()
            .map_err(|_| invalid("unknown gridline dash", property))?,
        ),
        None => None,
    };
    if parts.next().is_some() {
        return Err(invalid("a gridline is color:width:dash", property));
    }
    Ok(Some(Some(Line { color, width, dash })))
}

/// The chart part itself has no indication of a host theme.
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsb"))]
pub(crate) fn has_theme(package: &litchi_opc::OpcPackage) -> bool {
    package
        .iter_parts()
        .any(|p| p.content_type() == litchi_opc::constants::content_type::OFC_THEME)
}

fn without_theme(format: &mut SeriesFormat) {
    if let SeriesFormat::Alpha(v) = *format {
        *format = SeriesFormat::AlphaWithoutTheme(v);
    }
}

/// The admitted values of a chart `add` the two hosts share; geometry and
/// placement stay with the host adapter.
#[derive(Debug, Default)]
pub(crate) struct AddProps {
    pub(crate) reference: Option<Box<ReferenceLine>>,
    pub(crate) formatting: Option<Box<formatting::Changes>>,
    pub(crate) requested: Vec<FormatKey>,
    pub(crate) markers: defaults::Markers,
    pub(crate) axis_changes: axis::Changes,
    pub(crate) variant: Option<Variant>,
    pub(crate) title: Option<String>,
    pub(crate) legend: Option<Option<LegendPosition>>,
    pub(crate) categories: Option<Vec<String>>,
    pub(crate) data: Option<Vec<Series>>,
    pub(crate) category_axis_title: Option<String>,
    pub(crate) value_axis_title: Option<String>,
    pub(crate) appearance: Appearance,
    pub(crate) formats: Vec<SeriesFormat>,
    pub(crate) secondary: Option<String>,
    /// The `series{N}` and `series{N}.*` keys, one entry per number in
    /// first-assignment order.
    pub(crate) numbered: Vec<Numbered>,
    /// A combo chart's series families (`comboTypes`).
    pub(crate) combo_types: Option<Vec<Kind>>,
    /// How many leading series of a combo chart are columns (`comboSplit`).
    pub(crate) combo_split: Option<usize>,
}

impl AddProps {
    pub(crate) fn resolve_theme(&mut self, has_theme: impl FnOnce() -> Result<bool>) -> Result<()> {
        if self
            .formats
            .iter()
            .any(|f| matches!(f, SeriesFormat::Alpha(_)))
            && !has_theme()?
        {
            self.formats.iter_mut().for_each(without_theme);
        }
        Ok(())
    }

    /// The entry of a series number, created on its first key.
    fn numbered_entry(&mut self, number: usize) -> &mut Numbered {
        let position = match self
            .numbered
            .iter()
            .position(|entry| entry.number == number)
        {
            Some(position) => position,
            None => {
                self.numbered.push(Numbered {
                    number,
                    ..Numbered::default()
                });
                self.numbered.len() - 1
            },
        };
        &mut self.numbered[position]
    }

    /// Whether `series{N}` keys define series of their own.
    #[cfg(feature = "ods")]
    pub(crate) fn defines_series(&self) -> bool {
        self.numbered.iter().any(Numbered::defines)
    }

    /// Admit a `series{N}` value: `Name:1,2,3` (the last `:` splits the
    /// name), or bare values named `Series N` (OfficeCLI).
    pub(crate) fn numbered_series(&mut self, number: usize, text: &str) -> Result<()> {
        let property = NUMBERED_SERIES[number - 1];
        if is_range_reference(text) {
            return Err(range_refused(property));
        }
        let (name, values) = match text.rsplit_once(':') {
            Some((name, values)) => (Some(name.trim().to_owned()), values),
            None => (None, text),
        };
        let values = parse_values(values, property)?;
        self.numbered_entry(number).legacy = Some((name, values));
        Ok(())
    }

    /// Admit a dotted `series{N}.name`, `.values` or `.color` value.
    pub(crate) fn dotted_series(
        &mut self,
        number: usize,
        field: SeriesField,
        text: &str,
    ) -> Result<()> {
        let property = dotted_key(number, field);
        match field {
            SeriesField::Name => {
                let name = bounded(text, property)?.to_owned();
                self.numbered_entry(number).name = Some(name);
            },
            SeriesField::Values => {
                if is_range_reference(text) {
                    return Err(range_refused(property));
                }
                let values = parse_values(text, property)?;
                self.numbered_entry(number).values = Some(values);
            },
            SeriesField::Color => {
                let color = argb(text, property)?;
                self.numbered_entry(number).color = Some(color);
            },
        }
        Ok(())
    }

    /// Admit one formatting key.
    pub(crate) fn format(&mut self, key: FormatKey, value: Option<Scalar<'_>>) -> Result<()> {
        let text = || match value {
            Some(Scalar::Text(text) | Scalar::Token(text)) => text.to_owned(),
            _ => String::new(),
        };
        let int = || match value {
            Some(Scalar::Int(value)) => value,
            _ => 0,
        };
        let number = || match value {
            Some(Scalar::Number(value)) => value,
            Some(Scalar::Int(value)) => value as f64,
            _ => 0.0,
        };
        let flag = || matches!(value, Some(Scalar::Bool(true)));
        let unsigned = |property: &'static str| {
            u32::try_from(int()).map_err(|_| invalid("the value cannot be negative", property))
        };
        if key == FormatKey::ColorRule && rules::clear(value) {
            return Ok(());
        }
        points::check_markers(&self.requested, key)?;
        rules::conflicts(&self.requested, key)?;
        if key == FormatKey::ShowMarkers
            && defaults::skip_show(self.variant.map_or(Kind::Column, |v| v.kind), value)
        {
            return Ok(());
        }
        self.requested.push(key);
        let appearance = &mut self.appearance;
        match key {
            FormatKey::Preset => return self.preset(value),
            FormatKey::ColorRule => self.formats.push(rules::parse(
                value,
                Some(self.variant.unwrap_or(Variant::new(Kind::Column))),
            )?),
            FormatKey::ReferenceLine => {
                self.reference = reference::parse(
                    value,
                    Some(self.variant.unwrap_or(Variant::new(Kind::Column))),
                )?
            },
            FormatKey::Detail(i) => self.formats.push(points::add(i, value)?),
            FormatKey::Formatting(field) => {
                return formatting::assign(
                    self.formatting.get_or_insert_default(),
                    field,
                    value,
                    self.variant.is_some_and(|v| v.kind.is_extended()),
                );
            },
            FormatKey::Axis(i) => axis::chart_changes(&mut self.axis_changes, None, i, value)?,
            FormatKey::Series(i) => self
                .formats
                .extend(series::formats(FORMAT_PROPS[usize::from(i)].1.name, value)?),
            FormatKey::SecondaryAxis => self.secondary = Some(text()),
            FormatKey::Colors => {
                appearance.colors = text()
                    .split(',')
                    .map(|color| argb(color, "colors"))
                    .collect::<Result<_>>()?;
            },
            FormatKey::DataLabels => {
                let text = text();
                let mut labels = Labels {
                    position: appearance.labels.and_then(|labels| labels.position),
                    ..Labels::default()
                };
                for item in text.split(',') {
                    match item.trim().to_ascii_lowercase().as_str() {
                        "true" | "show" | "value" | "values" | "val" => labels.value = true,
                        "category" | "cat" | "categoryname" => labels.category = true,
                        "series" | "seriesname" | "ser" => labels.series = true,
                        "percent" | "percentage" | "pct" => labels.percent = true,
                        "false" | "none" | "hide" => {},
                        // A position word shows values there (OfficeCLI).
                        other if label_position(other).is_some() => {
                            labels.value = true;
                            labels.position = label_position(other);
                        },
                        _ => {
                            return Err(invalid("unknown data-label content", "dataLabels")
                                .with_suggestion("use true, none, or a list of value, category, series and percent"));
                        },
                    }
                }
                appearance.labels = Some(labels);
            },
            FormatKey::LabelPos => {
                let position = label_position(&text().trim().to_ascii_lowercase())
                    .ok_or_else(|| invalid("unknown data-label position", "labelPos"))?;
                let mut labels = appearance.labels.unwrap_or(Labels {
                    value: true,
                    ..Labels::default()
                });
                labels.position = Some(position);
                appearance.labels = Some(labels);
            },
            FormatKey::VaryColors => appearance.vary_colors = Some(flag()),
            FormatKey::GapWidth => appearance.gap_width = Some(unsigned("gapWidth")?),
            FormatKey::Overlap => {
                appearance.overlap = Some(
                    i32::try_from(int())
                        .map_err(|_| invalid("overlap is -100 to 100", "overlap"))?,
                );
            },
            FormatKey::HoleSize => appearance.hole_size = Some(unsigned("holeSize")?),
            FormatKey::FirstSliceAngle => {
                appearance.first_slice_angle = Some(unsigned("firstSliceAngle")?);
            },
            FormatKey::ScatterStyle => {
                appearance.scatter_style =
                    Some(match text().trim().to_ascii_lowercase().as_str() {
                        "line" | "lineonly" => ScatterStyle::Line,
                        "linemarker" => ScatterStyle::LineMarker,
                        "marker" | "markeronly" => ScatterStyle::Marker,
                        "smooth" | "smoothline" => ScatterStyle::Smooth,
                        "smoothmarker" => ScatterStyle::SmoothMarker,
                        "none" => ScatterStyle::None,
                        _ => return Err(invalid("unknown scatter style", "scatterStyle")),
                    });
            },
            FormatKey::RadarStyle => {
                appearance.radar_style = Some(match text().trim().to_ascii_lowercase().as_str() {
                    "standard" => RadarStyle::Standard,
                    "marker" => RadarStyle::Marker,
                    "filled" => RadarStyle::Filled,
                    _ => return Err(invalid("unknown radar style", "radarStyle")),
                });
            },
            FormatKey::Smooth => appearance.smooth = Some(flag()),
            FormatKey::Explosion => appearance.explosion = Some(unsigned("explosion")?),
            FormatKey::LegendOverlay => appearance.legend_overlay = Some(flag()),
            FormatKey::AutoTitleDeleted => appearance.auto_title_deleted = Some(flag()),
            FormatKey::AxisMin => appearance.axis_min = Some(number()),
            FormatKey::AxisMax => appearance.axis_max = Some(number()),
            FormatKey::MajorUnit => appearance.major_unit = Some(number()),
            FormatKey::Gridlines => match gridline(&text(), "gridlines")? {
                Some(line) => {
                    appearance.hide_gridlines = false;
                    appearance.gridlines = Some(line);
                },
                None => appearance.hide_gridlines = true,
            },
            FormatKey::MinorGridlines => {
                appearance.minor_gridlines = gridline(&text(), "minorGridlines")?;
            },
            FormatKey::ComboTypes => {
                let kinds = text()
                    .split(',')
                    .map(|kind| match kind.trim().to_ascii_lowercase().as_str() {
                        "column" | "col" | "bar" => Ok(Kind::Column),
                        "line" => Ok(Kind::Line),
                        "area" => Ok(Kind::Area),
                        _ => Err(invalid(
                            "a combo chart mixes column, line and area series",
                            "comboTypes",
                        )),
                    })
                    .collect::<Result<Vec<_>>>()?;
                self.combo_types = Some(kinds);
            },
            FormatKey::ComboSplit => {
                self.combo_split = Some(
                    usize::try_from(int())
                        .map_err(|_| invalid("comboSplit cannot be negative", "comboSplit"))?,
                );
            },
            FormatKey::Marker => {
                let text = text();
                let mut parts = text.split(':');
                appearance.marker = Some(marker(parts.next().unwrap_or_default())?);
                if let Some(size) = parts.next() {
                    appearance.marker_size =
                        Some(size.trim().parse::<u32>().map_err(|_| {
                            invalid("a marker size is a number of points", "marker")
                        })?);
                }
                if let Some(color) = parts.next() {
                    appearance.marker_color = Some(rgb(color, "marker")?);
                }
                if parts.next().is_some() {
                    return Err(invalid("a marker is symbol:size:color", "marker"));
                }
            },
            FormatKey::MarkerSize => appearance.marker_size = Some(unsigned("markerSize")?),
            FormatKey::ShowMarkers => {
                if !flag() {
                    appearance.marker = Some(MarkerStyle::None);
                } else if matches!(appearance.marker, None | Some(MarkerStyle::None)) {
                    appearance.marker = Some(MarkerStyle::Auto);
                }
            },
            FormatKey::LineWidth => appearance.line_width = Some(number()),
            FormatKey::View3d => {
                let text = text();
                let parts = text
                    .split(',')
                    .map(|part| {
                        part.trim()
                            .parse::<u32>()
                            .map_err(|_| invalid("view3d is rotX,rotY,perspective", "view3d"))
                    })
                    .collect::<Result<Vec<_>>>()?;
                appearance.view_3d = Some(match parts.as_slice() {
                    [x] => (*x, 0, None),
                    [x, y] => (*x, *y, None),
                    [x, y, perspective] => (*x, *y, Some(*perspective)),
                    _ => return Err(invalid("view3d is rotX,rotY,perspective", "view3d")),
                });
            },
            FormatKey::IncreaseColor => {
                appearance.increase_color = Some(argb(&text(), "increaseColor")?);
            },
            FormatKey::DecreaseColor => {
                appearance.decrease_color = Some(argb(&text(), "decreaseColor")?);
            },
            FormatKey::TotalColor => appearance.total_color = Some(argb(&text(), "totalColor")?),
            FormatKey::BinCount => {
                let bins = appearance.bins.get_or_insert_with(Bins::default);
                bins.count = Some(
                    u32::try_from(int())
                        .ok()
                        .filter(|count| *count > 0)
                        .ok_or_else(|| invalid("binCount is a positive count", "binCount"))?,
                );
                bins.size = None;
            },
            FormatKey::BinSize => {
                let bins = appearance.bins.get_or_insert_with(Bins::default);
                bins.size = Some(number()).filter(|size| *size > 0.0);
                if bins.size.is_none() {
                    return Err(invalid("binSize is a positive width", "binSize"));
                }
                bins.count = None;
            },
            FormatKey::IntervalClosed => {
                let bins = appearance.bins.get_or_insert_with(Bins::default);
                bins.closed_left = match text().trim().to_ascii_lowercase().as_str() {
                    "l" | "left" => true,
                    "r" | "right" => false,
                    _ => return Err(invalid("intervalClosed is l or r", "intervalClosed")),
                };
            },
            FormatKey::OverflowBin => {
                appearance.bins.get_or_insert_with(Bins::default).overflow = Some(number());
            },
            FormatKey::UnderflowBin => {
                appearance.bins.get_or_insert_with(Bins::default).underflow = Some(number());
            },
            FormatKey::QuartileMethod => {
                appearance.quartile_method =
                    Some(match text().trim().to_ascii_lowercase().as_str() {
                        "exclusive" => QuartileMethod::Exclusive,
                        "inclusive" => QuartileMethod::Inclusive,
                        _ => {
                            return Err(invalid(
                                "quartileMethod is exclusive or inclusive",
                                "quartileMethod",
                            ));
                        },
                    });
            },
            FormatKey::ParentLabelLayout => {
                appearance.parent_labels =
                    Some(match text().trim().to_ascii_lowercase().as_str() {
                        "overlapping" | "overlap" => ParentLabels::Overlapping,
                        "banner" => ParentLabels::Banner,
                        "none" => ParentLabels::None,
                        _ => {
                            return Err(invalid(
                                "parentLabelLayout is overlapping, banner or none",
                                "parentLabelLayout",
                            ));
                        },
                    });
            },
        }
        self.markers.assign(key, value)
    }

    /// Build the chart spec; the chart type defaults to `column` (OfficeCLI)
    /// and the legend to `bottom`.
    pub(crate) fn into_chart(
        mut self,
    ) -> Result<(Spec, axis::Changes, Option<Box<formatting::Changes>>)> {
        let mut formatting = self.formatting.take();
        let mut changes = std::mem::take(&mut self.axis_changes);
        let mut spec = self.into_spec()?;
        admission::extended(&mut spec, &mut changes, &mut formatting)?;
        axis::validate_spec(&spec, &mut changes)?;
        if let Some(change) = &mut formatting {
            change.check_spec(&mut spec)?;
            spec.prepare_point_fills(&mut change.format);
            if change.only_layouts() {
                formatting = None;
            }
        }
        Ok((spec, changes, formatting))
    }

    fn into_spec(mut self) -> Result<Spec> {
        self.numbered.sort_by_key(|entry| entry.number);
        let defined = self.numbered.iter().any(Numbered::defines);
        if defined {
            if self.data.is_some() {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "a chart takes data or series{N}, not both",
                )
                .with_property_wire("data"));
            }
            let mut series = Vec::with_capacity(self.numbered.len());
            for entry in self.numbered.drain(..) {
                if !entry.defines() {
                    // A color for a number no other key defines.
                    return Err(invalid(
                        "the color names a series that no series{N} key defines",
                        dotted_key(entry.number, SeriesField::Color),
                    ));
                }
                series.push(entry.into_series()?);
            }
            self.data = Some(series);
        } else if let Some(data) = &mut self.data {
            // `series{N}.color` alone colors the Nth series of `data`
            // (OfficeCLI merges it over the `colors` palette).
            for entry in self.numbered.drain(..) {
                let property = dotted_key(entry.number, SeriesField::Color);
                let series = data.get_mut(entry.number - 1).ok_or_else(|| {
                    invalid("the color names a series beyond the chart's data", property)
                })?;
                series.color = entry.color;
            }
        }
        let mut data = self.data.take().ok_or_else(|| {
            Error::new(Code::MissingProperty, "a chart needs data")
                .with_property_wire("data")
                .with_suggestion("pass data=Name:1,2,3;Other:4,5,6")
        })?;
        let variant = self.variant.unwrap_or(Variant::new(Kind::Column));
        // A one-series family given `Start:100,Q1:-30,...` (one single-value
        // series per item) takes the items as its points, their names as its
        // categories (OfficeCLI's waterfall flattening).
        if matches!(
            variant.kind,
            Kind::Waterfall | Kind::Funnel | Kind::Treemap | Kind::Sunburst | Kind::Pareto
        ) && data.len() > 1
            && data.iter().all(|series| series.values.len() == 1)
        {
            if self.categories.is_none() {
                self.categories = Some(data.iter().map(|series| series.name.clone()).collect());
            }
            let values = data.iter().map(|series| series.values[0]).collect();
            data = vec![Series::new("Series 1", values)];
        }
        let mut spec = Spec::new(variant);
        self.finish_preset(&mut spec, data.len());
        if let Some(title) = self.title {
            spec = spec.with_title(title);
        }
        if let Some(categories) = self.categories {
            spec = spec.with_categories(categories);
        }
        for series in data {
            spec = spec.with_series(series);
        }
        if let Some(legend) = self.legend {
            spec = spec.with_legend(legend);
        }
        if let Some(title) = self.category_axis_title {
            spec = admission::axis_title(spec, true, Some(title))?;
        }
        if let Some(title) = self.value_axis_title {
            spec = admission::axis_title(spec, false, Some(title))?;
        }
        let secondary = series::axis_indices(
            self.secondary.as_deref().unwrap_or_default(),
            spec.series().len(),
        )?;
        spec = spec
            .with_appearance(self.appearance)
            .with_series_formats(self.formats)
            .with_secondary_axis(secondary);
        if spec.variant().kind == Kind::Combo {
            let kinds = match (self.combo_types, self.combo_split) {
                (Some(kinds), _) => kinds,
                (None, Some(split)) => (0..spec.series().len())
                    .map(|index| {
                        if index < split {
                            Kind::Column
                        } else {
                            Kind::Line
                        }
                    })
                    .collect(),
                (None, None) => Vec::new(),
            };
            spec = spec.with_series_kinds(kinds);
        }
        if let Some(line) = self.reference {
            reference::check_data(&spec)?;
            spec = spec.with_reference_line(*line);
        }
        admission::validate(&spec, &self.requested)?;
        defaults::check_add(&spec, &self.requested);
        Ok(spec)
    }
}

/// The role of a chart axis, its OfficeCLI `role` key.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Role {
    Category,
    Value,
    Value2,
    Series,
}

#[cfg_attr(
    not(any(feature = "pptx", feature = "xlsx")),
    allow(dead_code, reason = "DOCX charts have no series or axis nodes yet")
)]
impl Role {
    pub(crate) const fn name(self) -> &'static str {
        match self {
            Self::Category => "category",
            Self::Value => "value",
            Self::Value2 => "value2",
            Self::Series => "series",
        }
    }

    pub(crate) fn parse(text: &str) -> Option<Self> {
        match text.trim().to_ascii_lowercase().as_str() {
            "category" | "cat" | "x" => Some(Self::Category),
            "value" | "val" | "y" => Some(Self::Value),
            "value2" => Some(Self::Value2),
            "series" | "ser" | "z" => Some(Self::Series),
            _ => None,
        }
    }
}

/// One series of a chart, as its node prints it.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct SeriesSummary {
    /// The stable `c:idx` the editor selects the series by (its position
    /// for an extended chart).
    pub(crate) index: u32,
    pub(crate) name: Option<String>,
    pub(crate) values: Vec<f64>,
    pub(crate) categories: Vec<String>,
    /// The series' own fill, `RRGGBB` or `AARRGGBB`.
    pub(crate) color: Option<String>,
}

/// One axis of a chart, as its node prints it.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct AxisSummary {
    pub(crate) id: u32,
    pub(crate) role: Role,
    pub(crate) title: Option<String>,
    /// The scaling minimum of a value axis.
    pub(crate) min: Option<f64>,
    /// The scaling maximum of a value axis.
    pub(crate) max: Option<f64>,
    /// The concrete kind, absent on extended charts.
    pub(crate) kind: Option<AxisType>,
}

/// The read projection of one chart part.
#[derive(Debug, Clone)]
pub(crate) struct Summary {
    reference: std::result::Result<Option<Box<reference::Target>>, ()>,
    header: Header,
    formatting: std::sync::OnceLock<std::sync::Arc<Formatting>>,
    pub(crate) variant: Option<Variant>,
    pub(crate) title: Option<String>,
    pub(crate) legend: Option<LegendPosition>,
    pub(crate) series: Vec<SeriesSummary>,
    pub(crate) axes: Vec<AxisSummary>,
    /// The authoring spec the part reads as, when it has one; the source of
    /// the formatting keys' values and of rebuilt parts. Built on first use
    /// from the typed chart (an extended chart's is built at once).
    spec: std::sync::OnceLock<Option<Spec>>,
    /// The typed chart of an ordinary part, kept for [`Self::spec`].
    chart: Option<std::sync::Arc<Chart>>,
    /// Whether the part is an extended (`cx:chartSpace`) chart.
    pub(crate) extended: bool,
}

fn title_text(title: Option<&TitleText>) -> Option<String> {
    match title? {
        TitleText::Literal(rich) => Some(rich.text.clone()),
        TitleText::Reference(reference) => Some(reference.formula.clone()),
    }
}

/// The fill color of a series' shape properties.
fn series_color(series: &litchi_drawingml::chart::Series) -> Option<String> {
    let bytes = series.color_properties()?.as_xml();
    let xml = String::from_utf8_lossy(bytes);
    if xml.contains("alpha") {
        use super::chart_attr::get;
        for (fill, alpha) in [
            ("solidFill srgbClr", "solidFill srgbClr alpha"),
            ("ln solidFill srgbClr", "ln solidFill srgbClr alpha"),
        ] {
            if let Some(rgb) = get(bytes, fill, b"val") {
                let rgb = rgb.to_ascii_uppercase();
                if let Some(a) = get(bytes, alpha, b"val").and_then(|s| s.parse::<u32>().ok())
                    && a <= 100_000
                {
                    return Some(format!("{:02X}{rgb}", (a * 255 + 50_000) / 100_000));
                }
                return Some(rgb);
            }
        }
    }
    let start = xml.find("srgbClr")?;
    xml[start..]
        .split("val=\"")
        .nth(1)?
        .get(..6)
        .map(str::to_ascii_uppercase)
}

fn drawing_code(error: &litchi_drawingml::Error, invalid: Code, fallback: Code) -> Code {
    match error {
        litchi_drawingml::Error::Limit { .. } => Code::LimitExceeded,
        litchi_drawingml::Error::InvalidLimit { .. } => Code::InvalidArgument,
        litchi_drawingml::Error::PatchConflict => Code::InvalidInput,
        litchi_drawingml::Error::Invalid(_) | litchi_drawingml::Error::Geometry(_) => invalid,
        _ => fallback,
    }
}

fn parsed(error: litchi_drawingml::Error, context: &'static str) -> Error {
    let code = drawing_code(&error, Code::CorruptFile, Code::CorruptFile);
    Error::new(code, format!("{context}: {error}"))
}

impl Summary {
    /// Read a chart part: a `c:chartSpace`, or an extended `cx:chartSpace`.
    pub(crate) fn read(xml: &[u8]) -> Result<Self> {
        if litchi_drawingml::chart::chartex::is_chartex(xml) {
            let parsed = litchi_drawingml::chart::chartex::read(
                xml,
                &litchi_drawingml::chart::Limits::DEFAULT,
            )
            .map_err(|error| parsed(error, "chart part"))?;
            return Ok(Self::of_extended(parsed.spec));
        }
        let (chart, header) = litchi_drawingml::chart::reader::read_with_header(
            xml,
            &litchi_drawingml::chart::Limits::DEFAULT,
        )
        .map_err(|error| parsed(error, "chart part"))?;
        let mut summary = Self::of(chart);
        for (index, name) in &header.series_names {
            if let Some(series) = summary.series.iter_mut().find(|s| s.index == *index) {
                series.name = Some(name.clone());
            }
        }
        summary.header = header;
        Ok(summary)
    }

    /// The projection of an extended chart's spec: its series by position,
    /// and the category and value axes its family has.
    fn of_extended(spec: Spec) -> Self {
        let series = spec
            .series()
            .iter()
            .enumerate()
            .map(|(index, series)| SeriesSummary {
                index: u32::try_from(index).unwrap_or(u32::MAX),
                name: Some(series.name.clone()),
                values: series.values.clone(),
                categories: spec.categories().to_vec(),
                color: series.color.map(|color| color.to_string()),
            })
            .collect();
        let axes = match spec.variant().kind {
            Kind::Treemap | Kind::Sunburst => Vec::new(),
            Kind::Funnel => vec![AxisSummary {
                id: 0,
                role: Role::Category,
                title: spec.category_axis_title().map(str::to_owned),
                min: None,
                max: None,
                kind: None,
            }],
            _ => vec![
                AxisSummary {
                    id: 0,
                    role: Role::Category,
                    title: spec.category_axis_title().map(str::to_owned),
                    min: None,
                    max: None,
                    kind: None,
                },
                AxisSummary {
                    id: 1,
                    role: Role::Value,
                    title: spec.value_axis_title().map(str::to_owned),
                    min: spec.appearance().axis_min,
                    max: spec.appearance().axis_max,
                    kind: None,
                },
            ],
        };
        Self {
            variant: Some(spec.variant()),
            title: spec.title().map(str::to_owned),
            legend: spec.legend(),
            series,
            axes,
            spec: std::sync::OnceLock::from(Some(spec)),
            chart: None,
            header: Header::default(),
            formatting: Default::default(),
            extended: true,
            reference: Ok(None),
        }
    }

    pub(crate) fn of(mut chart: Chart) -> Self {
        let reference = reference::take(&mut chart);
        let mut series: Vec<_> = chart
            .plot_area
            .type_groups
            .iter()
            .flat_map(|group: &TypeGroup| group.common().series.iter())
            .map(|series| SeriesSummary {
                index: series.index,
                name: title_text(series.title.as_ref()),
                values: series
                    .values
                    .as_ref()
                    .or(series.y_values.as_ref())
                    .map(|data| data.values.clone())
                    .unwrap_or_default(),
                categories: match (&series.categories, &series.x_values) {
                    (Some(categories), _) => categories.values.clone(),
                    (None, Some(x)) => x.values.iter().map(f64::to_string).collect(),
                    (None, None) => Vec::new(),
                },
                color: series_color(series),
            })
            .collect();
        let axes = chart
            .plot_area
            .axes
            .iter()
            .map(|axis| {
                let (role, common, range) = match axis {
                    Axis::Category(axis) => (Role::Category, &axis.common, (None, None)),
                    Axis::Date(axis) => (Role::Category, &axis.common, (None, None)),
                    Axis::Series(axis) => (Role::Series, &axis.common, (None, None)),
                    Axis::Value(axis) => (Role::Value, &axis.common, (axis.min, axis.max)),
                };
                AxisSummary {
                    id: common.axis_id,
                    role,
                    title: title_text(common.title.as_ref()),
                    min: range.0,
                    max: range.1,
                    kind: Some(axis.axis_type()),
                }
            })
            .collect::<Vec<_>>();
        // A scatter or bubble chart has two value axes: the first one is
        // its horizontal (category) axis.
        let mut axes = axes;
        if !axes.iter().any(|axis| axis.role == Role::Category)
            && let Some(first) = axes.iter_mut().find(|axis| axis.role == Role::Value)
        {
            first.role = Role::Category;
        }
        if let Some(secondary) = axes
            .iter_mut()
            .filter(|axis| axis.role == Role::Value)
            .nth(1)
        {
            secondary.role = Role::Value2;
        }
        if chart.plot_area.type_groups.len() > 1 {
            series.sort_by_key(|s| s.index);
        }
        Self {
            reference,
            variant: Variant::of(&chart),
            title: title_text(chart.title.as_ref()),
            legend: chart.legend.as_ref().map(|legend| legend.position),
            series,
            axes,
            spec: std::sync::OnceLock::new(),
            chart: Some(std::sync::Arc::new(chart)),
            header: Header::default(),
            formatting: Default::default(),
            extended: false,
        }
    }

    /// The authoring spec the part reads as, when it has one.
    pub(crate) fn spec(&self) -> Option<&Spec> {
        self.spec
            .get_or_init(|| {
                self.chart
                    .as_deref()
                    .and_then(|chart| Spec::of_source(chart, &self.header).ok())
            })
            .as_ref()
    }

    /// The chart's category labels: those of its first series.
    pub(crate) fn categories(&self) -> Option<&[String]> {
        self.series
            .first()
            .map(|series| series.categories.as_slice())
            .filter(|categories| !categories.is_empty())
    }

    /// The axis of a role.
    pub(crate) fn axis(&self, role: Role) -> Option<&AxisSummary> {
        self.axes.iter().find(|axis| axis.role == role)
    }

    /// The `chartType` name, when the chart is one an authored spec can be.
    pub(crate) fn chart_type(&self) -> Option<String> {
        self.variant.map(variant_name)
    }

    /// The value of a formatting key, read from the chart's spec; `None`
    /// when the chart does not set it (the application default applies).
    pub(crate) fn format(&self, key: FormatKey) -> Option<crate::node::Value<'static>> {
        if let FormatKey::Formatting(index) = key {
            use crate::node::Value;
            use formatting::Field;
            if self.extended {
                return extended::value(self.spec()?, index);
            }
            let chart = self.chart.as_ref()?;
            if index.is_layout() {
                return layout::value(chart, index);
            }
            if index.is_plot() {
                return plot::value(chart, index);
            }
            if let Some(font) = self.header.title_font.as_ref()
                && let Some(value) = formatting::title(font, index)
            {
                // An explicit non-bold run also overrides a bold title default.
                return (!matches!(value, Value::Bool(false))).then_some(value);
            }
            return Some(match index {
                Field::Style => text_value(chart.style?.to_string()),
                Field::RoundedCorners => Value::Bool(self.header.rounded_corners?),
                Field::TitleOverlay if chart.title.is_some() => Value::Bool(chart.title_overlay),
                Field::RotateX => Value::Int(chart.view_3d.as_ref()?.elevation()?),
                Field::RotateY => Value::Int(i64::from(chart.view_3d.as_ref()?.rot_y?)),
                Field::Perspective => Value::Int(i64::from(chart.view_3d.as_ref()?.perspective?)),
                _ => formatting::value(
                    self.formatting
                        .get_or_init(|| std::sync::Arc::new(Formatting::of(chart))),
                    index,
                )?,
            });
        }
        match key {
            FormatKey::ReferenceLine => self
                .reference
                .as_ref()
                .ok()?
                .as_deref()
                .and_then(reference::display),
            FormatKey::Detail(i) => points::value(self, i),
            FormatKey::Axis(i) => self.chart_axis_value(i),
            FormatKey::Series(i) => match FORMAT_PROPS[usize::from(i)].1.name {
                "showMarker" => self
                    .series_value(0, "marker")
                    .map(|v| crate::node::Value::Bool(v.as_str() != Some("none"))),
                name => self.series_value(0, name),
            },
            _ => format_value(self.spec()?, key),
        }
    }
}

fn text_value(text: impl Into<String>) -> crate::node::Value<'static> {
    crate::node::Value::Text(std::borrow::Cow::Owned(text.into()))
}

fn label_names(labels: Labels) -> String {
    let parts: Vec<&str> = [
        (labels.value, "value"),
        (labels.category, "category"),
        (labels.series, "series"),
        (labels.percent, "percent"),
    ]
    .into_iter()
    .filter_map(|(shown, name)| shown.then_some(name))
    .collect();
    if parts.is_empty() {
        "none".to_owned()
    } else {
        parts.join(",")
    }
}

fn label_position_name(position: DataLabelPosition) -> &'static str {
    match position {
        DataLabelPosition::OutsideEnd => "outsideEnd",
        DataLabelPosition::InsideEnd => "insideEnd",
        DataLabelPosition::InsideBase => "insideBase",
        DataLabelPosition::Center => "center",
        DataLabelPosition::BestFit => "bestFit",
        DataLabelPosition::Top => "top",
        DataLabelPosition::Bottom => "bottom",
        DataLabelPosition::Left => "left",
        DataLabelPosition::Right => "right",
    }
}

fn gridline_text(line: Option<&Line>) -> String {
    match line {
        None => "true".to_owned(),
        Some(line) => {
            let mut text = line.color.to_string();
            if let Some(width) = line.width {
                text.push(':');
                text.push_str(&width.to_string());
                if let Some(dash) = &line.dash {
                    text.push(':');
                    text.push_str(&dash.to_string());
                }
            }
            text
        },
    }
}

/// The value of a formatting key in a spec, in the grammar `add` accepts.
#[allow(
    clippy::too_many_lines,
    reason = "one arm per formatting key, mirroring AddProps::format"
)]
pub(crate) fn format_value(spec: &Spec, key: FormatKey) -> Option<crate::node::Value<'static>> {
    use crate::node::Value;
    let appearance = spec.appearance();
    let int = |value: u32| Value::Int(i64::from(value));
    let number = |value: f64| Value::number(value);
    Some(match key {
        FormatKey::Axis(_)
        | FormatKey::Formatting(_)
        | FormatKey::Detail(_)
        | FormatKey::ReferenceLine
        | FormatKey::ColorRule
        | FormatKey::Preset => return None,
        FormatKey::Colors => {
            let colors: Vec<String> = if appearance.colors.is_empty() {
                spec.series()
                    .iter()
                    .map(|series| series.color.map(|color| color.to_string()))
                    .collect::<Option<Vec<_>>>()?
            } else {
                appearance.colors.iter().map(ToString::to_string).collect()
            };
            if colors.is_empty() {
                return None;
            }
            text_value(colors.join(","))
        },
        FormatKey::DataLabels => text_value(label_names(appearance.labels?)),
        FormatKey::LabelPos => text_value(label_position_name(appearance.labels?.position?)),
        FormatKey::VaryColors => Value::Bool(appearance.vary_colors?),
        FormatKey::GapWidth => int(appearance.gap_width?),
        FormatKey::Overlap => Value::Int(i64::from(appearance.overlap?)),
        FormatKey::HoleSize => int(appearance.hole_size?),
        FormatKey::FirstSliceAngle => int(appearance.first_slice_angle?),
        FormatKey::ScatterStyle => text_value(match appearance.scatter_style? {
            ScatterStyle::Line => "line",
            ScatterStyle::LineMarker => "lineMarker",
            ScatterStyle::Marker => "marker",
            ScatterStyle::Smooth => "smooth",
            ScatterStyle::SmoothMarker => "smoothMarker",
            ScatterStyle::None => "none",
        }),
        FormatKey::RadarStyle => text_value(match appearance.radar_style? {
            RadarStyle::Standard => "standard",
            RadarStyle::Marker => "marker",
            RadarStyle::Filled => "filled",
        }),
        FormatKey::Smooth => Value::Bool(appearance.smooth?),
        FormatKey::Explosion => int(appearance.explosion?),
        FormatKey::LegendOverlay => Value::Bool(appearance.legend_overlay?),
        FormatKey::AutoTitleDeleted => Value::Bool(appearance.auto_title_deleted?),
        FormatKey::AxisMin => number(appearance.axis_min?)?,
        FormatKey::AxisMax => number(appearance.axis_max?)?,
        FormatKey::MajorUnit => number(appearance.major_unit?)?,
        FormatKey::Gridlines => {
            if appearance.hide_gridlines {
                text_value("none")
            } else {
                text_value(gridline_text(appearance.gridlines.as_ref()?.as_ref()))
            }
        },
        FormatKey::MinorGridlines => {
            text_value(gridline_text(appearance.minor_gridlines.as_ref()?.as_ref()))
        },
        FormatKey::ComboTypes => {
            if spec.variant().kind != Kind::Combo || spec.series_kinds().is_empty() {
                return None;
            }
            text_value(
                spec.series_kinds()
                    .iter()
                    .map(|kind| match kind {
                        Kind::Line => "line",
                        Kind::Area => "area",
                        _ => "column",
                    })
                    .collect::<Vec<_>>()
                    .join(","),
            )
        },
        FormatKey::Series(_) | FormatKey::SecondaryAxis | FormatKey::ComboSplit => return None,
        FormatKey::Marker => text_value(marker_name(appearance.marker?)),
        FormatKey::MarkerSize => int(appearance.marker_size?),
        FormatKey::ShowMarkers => {
            if appearance.marker? == MarkerStyle::None {
                Value::Bool(false)
            } else {
                return None;
            }
        },
        FormatKey::LineWidth => number(appearance.line_width?)?,
        FormatKey::View3d => {
            let (x, y, perspective) = appearance.view_3d?;
            text_value(match perspective {
                Some(perspective) => format!("{x},{y},{perspective}"),
                None => format!("{x},{y}"),
            })
        },
        FormatKey::IncreaseColor => text_value(appearance.increase_color?.to_string()),
        FormatKey::DecreaseColor => text_value(appearance.decrease_color?.to_string()),
        FormatKey::TotalColor => text_value(appearance.total_color?.to_string()),
        FormatKey::BinCount => int(appearance.bins?.count?),
        FormatKey::BinSize => number(appearance.bins?.size?)?,
        FormatKey::IntervalClosed => text_value(if appearance.bins?.closed_left {
            "l"
        } else {
            "r"
        }),
        FormatKey::OverflowBin => number(appearance.bins?.overflow?)?,
        FormatKey::UnderflowBin => number(appearance.bins?.underflow?)?,
        FormatKey::QuartileMethod => text_value(match appearance.quartile_method? {
            QuartileMethod::Exclusive => "exclusive",
            QuartileMethod::Inclusive => "inclusive",
        }),
        FormatKey::ParentLabelLayout => text_value(match appearance.parent_labels? {
            ParentLabels::Overlapping => "overlapping",
            ParentLabels::Banner => "banner",
            ParentLabels::None => "none",
        }),
    })
}

fn marker_name(style: MarkerStyle) -> &'static str {
    match style {
        MarkerStyle::Circle => "circle",
        MarkerStyle::Dash => "dash",
        MarkerStyle::Diamond => "diamond",
        MarkerStyle::Dot => "dot",
        MarkerStyle::None => "none",
        MarkerStyle::Plus => "plus",
        MarkerStyle::Square => "square",
        MarkerStyle::Star => "star",
        MarkerStyle::Triangle => "triangle",
        MarkerStyle::X => "x",
        MarkerStyle::Auto => "auto",
        _ => "auto",
    }
}

/// A chart part whose projection is read on first use: a path that only
/// edits the chart (a title `set`) never decodes it twice.
#[derive(Debug)]
pub(crate) struct LazySummary {
    pub(super) xml: Vec<u8>,
    summary: std::sync::OnceLock<std::sync::Arc<Summary>>,
}

#[cfg_attr(
    not(feature = "xlsx"),
    allow(dead_code, reason = "only worksheet charts are resolved lazily")
)]
impl LazySummary {
    pub(crate) const fn new(xml: Vec<u8>) -> Self {
        Self {
            xml,
            summary: std::sync::OnceLock::new(),
        }
    }

    /// The projection, read once.
    pub(crate) fn get(&self) -> Result<&std::sync::Arc<Summary>> {
        if let Some(summary) = self.summary.get() {
            return Ok(summary);
        }
        let summary = std::sync::Arc::new(Summary::read(&self.xml)?);
        Ok(self.summary.get_or_init(|| summary))
    }
}

/// Join numbers the way OfficeCLI prints a series' values.
#[cfg_attr(
    not(any(feature = "pptx", feature = "xlsx")),
    allow(dead_code, reason = "DOCX charts have no series or axis nodes yet")
)]
pub(crate) fn join_values(values: &[f64]) -> String {
    let mut out = String::new();
    for (index, value) in values.iter().enumerate() {
        if index > 0 {
            out.push(',');
        }
        out.push_str(&value.to_string());
    }
    out
}

/// What one chart, series or axis `set` changes, applied in one chart edit:
/// source-preserving for titles, the legend, names, values, categories,
/// series colors and axis ranges; a rebuild from the chart's spec for a
/// changed family, replaced data, formatting keys, and every edit of an
/// extended chart.
#[derive(Debug, Default)]
pub(crate) struct ChartEdit {
    pub(crate) reference: Option<Box<reference::Change>>,
    pub(crate) requested: Vec<FormatKey>,
    pub(crate) markers: defaults::Markers,
    pub(crate) formatting: Option<Box<formatting::Changes>>,
    /// Already read by the host when resolving chart-level scale and gridline keys.
    pub(crate) axis_source: Option<std::sync::Arc<Chart>>,
    pub(crate) axis_changes: axis::Changes,
    pub(crate) title: Option<Option<String>>,
    pub(crate) legend: Option<Option<LegendPosition>>,
    pub(crate) categories: Option<Vec<String>>,
    pub(crate) formats: Vec<(Option<u32>, &'static str, SeriesFormat)>,
    pub(crate) sources: Vec<series::Source>,
    pub(crate) series_names: Vec<(u32, Option<String>)>,
    pub(crate) series_values: Vec<(u32, Vec<f64>)>,
    pub(crate) series_colors: Vec<(u32, Option<Argb>)>,
    pub(crate) axis_titles: Vec<(u32, Option<String>)>,
    /// `(axis id, minimum, maximum)`: the complete new range.
    pub(crate) axis_ranges: Vec<(u32, Option<f64>, Option<f64>)>,
    /// The spec a rebuild writes, once a key needs one.
    pub(crate) rebuild: Option<Spec>,
    /// The formatting assignment that needs a rebuild. Other keys can still
    /// use the source-preserving editor if this one is skipped.
    pub(crate) rebuild_format: Option<FormatKey>,
    /// Whether the rebuild replaced the series (`data`).
    pub(crate) data_replaced: bool,
}

/// The result of applying a [`ChartEdit`].
#[cfg_attr(
    not(any(feature = "pptx", feature = "docx")),
    allow(
        dead_code,
        reason = "only PPTX and DOCX charts carry an embedded workbook"
    )
)]
pub(crate) struct Edited {
    /// The new chart-space XML.
    pub(crate) xml: Vec<u8>,
    /// Whether the edit changed the chart's data (values or categories),
    /// which an embedded workbook must follow.
    pub(crate) data_changed: bool,
    /// Whether the edit renamed a series, which an embedded workbook's
    /// header row may follow.
    pub(crate) names_changed: bool,
    /// The spec of a rebuilt part, from which an embedded workbook is
    /// regenerated.
    pub(crate) spec: Option<Spec>,
}

pub(super) fn native(error: litchi_drawingml::Error, property: &'static str) -> Error {
    let code = drawing_code(&error, Code::InvalidValue, Code::CorruptFile);
    Error::new(code, error.to_string()).with_property_wire(property)
}

fn not_authored(property: &'static str) -> Error {
    Error::new(
        Code::UnsupportedCapability,
        "this change rebuilds the chart, and the chart has content its spec cannot carry",
    )
    .with_property_wire(property)
    .with_suggestion("remove the chart and add it again with the new values")
}

impl ChartEdit {
    pub(crate) fn resolve_theme(&mut self, has_theme: impl FnOnce() -> Result<bool>) -> Result<()> {
        if self
            .formats
            .iter()
            .any(|(_, _, f)| matches!(f, SeriesFormat::Alpha(_)))
            && !has_theme()?
        {
            for (_, _, f) in &mut self.formats {
                without_theme(f);
            }
        }
        Ok(())
    }

    /// The spec a rebuild starts from: the chart's own, read from its part.
    pub(crate) fn rebuild(
        &mut self,
        summary: &Summary,
        property: &'static str,
    ) -> Result<&mut Spec> {
        if self.rebuild.is_none() {
            let spec = summary
                .spec()
                .cloned()
                .ok_or_else(|| not_authored(property))?;
            self.rebuild = Some(spec);
        }
        Ok(self
            .rebuild
            .get_or_insert_with(|| unreachable!("set above")))
    }

    /// Admit a `chartType` set: the same part family (ordinary or extended).
    pub(crate) fn chart_type(&mut self, summary: &Summary, text: &str) -> Result<()> {
        let variant = parse_variant(text)?;
        if !matches!(variant.kind, Kind::Column | Kind::Bar | Kind::Combo)
            && summary
                .chart
                .as_deref()
                .and_then(SeriesFormat::color_rule)
                .is_some()
        {
            return Err(admission::unsupported(
                "chartType",
                "this plot cannot display a color rule. Clear colorRule first with --clear colorRule",
            ));
        }
        if variant.kind.is_extended() != summary.extended {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "an ordinary chart and an extended chart are different parts",
            )
            .with_property_wire("chartType")
            .with_suggestion("remove the chart and add it again as the new type"));
        }
        let spec = self.rebuild(summary, "chartType")?;
        let next = spec.clone().with_variant(variant);
        *spec = if variant.kind == Kind::Combo || spec.variant().kind == Kind::Combo {
            next.with_series_kinds(Vec::new())
        } else {
            next
        };
        Ok(())
    }

    /// Admit a `data` set: the series replaced; the categories kept unless
    /// the edit sets them too.
    pub(crate) fn data(&mut self, summary: &Summary, text: &str) -> Result<()> {
        let series = parse_data(text)?;
        let spec = self.rebuild(summary, "data")?;
        let categories = spec.categories().to_vec();
        *spec = spec.clone().with_data(categories, series);
        self.data_replaced = true;
        Ok(())
    }

    /// Admit a formatting key set.
    pub(crate) fn format(
        &mut self,
        summary: &Summary,
        key: FormatKey,
        property: &'static str,
        value: Option<Scalar<'_>>,
    ) -> Result<()> {
        let variant = self.rebuild.as_ref().map(Spec::variant).or(summary.variant);
        points::check_markers(&self.requested, key)?;
        rules::conflicts(&self.requested, key)?;
        if let FormatKey::Detail(i) = key {
            return self.detail(summary, i, value);
        }
        if key == FormatKey::ColorRule {
            if self.requested.contains(&key) {
                return Err(Assigned::duplicate(rules::KEY, property));
            }
            self.requested.push(key);
            if let Some(change) = rules::edit(summary, value, variant)? {
                self.formats.push((None, rules::KEY, change));
            }
            return Ok(());
        }
        if key == FormatKey::ReferenceLine {
            if self.reference.is_some() {
                return Err(Assigned::duplicate(reference::KEY, property));
            }
            return self.set_reference(summary, variant, value);
        }
        if key == FormatKey::Preset {
            if self.requested.contains(&key) {
                return Err(Assigned::duplicate("preset", property));
            }
            self.requested.push(key);
            return self.preset(summary, value);
        }
        if defaults::skip_set(variant, key, value)? {
            return Ok(());
        }
        self.requested.push(key);
        if summary.extended && !matches!(key, FormatKey::Formatting(_)) {
            self.rebuild_format.get_or_insert(key);
        }
        if let FormatKey::Formatting(index) = key {
            if summary.extended {
                self.rebuild(summary, property)?;
            }
            return formatting::assign(
                self.formatting.get_or_insert_default(),
                index,
                value,
                summary.extended,
            );
        }
        if let FormatKey::Axis(i) = key {
            if summary.extended {
                let spec = self.rebuild(summary, property)?;
                let change = axis::parse(i, value)?;
                admission::check(spec, &[key])?;
                return admission::apply_axis(spec, change);
            }
            return axis::chart_changes(&mut self.axis_changes, Some(summary), i, value)
                .map_err(|err| admission::axis_error(err, property));
        }
        if !summary.extended
            && variant == summary.variant
            && matches!(key, FormatKey::Gridlines | FormatKey::MinorGridlines)
            && let Some(Scalar::Text(text)) = value
        {
            let toggle = gridline(text, property)?;
            if summary.axis(Role::Value).is_none() {
                return Err(admission::unsupported(
                    property,
                    "the chart has no value axis",
                ));
            }
            if matches!(toggle, None | Some(None)) {
                self.axis_source.clone_from(&summary.chart);
                let name = if key == FormatKey::Gridlines {
                    axis::Key::MajorGridlines
                } else {
                    axis::Key::MinorGridlines
                };
                return axis::chart_changes(
                    &mut self.axis_changes,
                    Some(summary),
                    name,
                    Some(Scalar::Bool(toggle.is_some())),
                );
            }
        }
        if !summary.extended
            && matches!(
                key,
                FormatKey::AxisMin | FormatKey::AxisMax | FormatKey::MajorUnit
            )
        {
            let current = summary
                .axis(Role::Value)
                .ok_or_else(|| admission::unsupported(property, "the chart has no value axis"))?;
            self.axis_source.clone_from(&summary.chart);
            return self.set_axis(
                current,
                match key {
                    FormatKey::AxisMin => "min",
                    FormatKey::AxisMax => "max",
                    _ => "majorUnit",
                },
                value,
            );
        }
        if matches!(
            key,
            FormatKey::Series(_)
                | FormatKey::Marker
                | FormatKey::MarkerSize
                | FormatKey::LineWidth
                | FormatKey::Smooth
        ) {
            let formats = series::formats(property, value)?;
            self.markers.assign(key, value)?;
            if summary.extended {
                return Err(admission::unsupported(
                    property,
                    "series styling requires a classic chart",
                ));
            }
            self.formats
                .extend(formats.into_iter().map(|f| (None, property, f)));
            return Ok(());
        }
        if self.rebuild.is_none() {
            self.rebuild_format = Some(key);
        }
        self.markers.assign(key, value)?;
        let spec = self.rebuild(summary, property)?;
        let mut props = AddProps {
            variant,
            appearance: spec.appearance().clone(),
            ..AddProps::default()
        };
        props.format(key, value)?;
        if let Some(kinds) = props.combo_types {
            *spec = spec.clone().with_series_kinds(kinds);
        } else if let Some(split) = props.combo_split {
            let kinds = (0..spec.series().len())
                .map(|i| if i < split { Kind::Column } else { Kind::Line })
                .collect();
            *spec = spec.clone().with_series_kinds(kinds);
        }
        if key == FormatKey::Colors && summary.extended {
            for series in spec
                .series_mut()
                .iter_mut()
                .take(props.appearance.colors.len())
            {
                series.color = None;
            }
        }
        if key == FormatKey::SecondaryAxis {
            let indices = series::axis_indices(
                props.secondary.as_deref().unwrap_or_default(),
                spec.series().len(),
            )?;
            *spec = spec.clone().with_secondary_axis(indices);
        }
        *spec.appearance_mut() = props.appearance;
        Ok(())
    }

    /// Admit a chart-level `series{N}.name`, `.values` or `.color` set: the
    /// `N`th series of the chart in reading order (the `series[N]` node).
    pub(crate) fn dotted_series(
        &mut self,
        summary: &Summary,
        number: usize,
        field: SeriesField,
        text: Option<String>,
    ) -> Result<()> {
        let property = dotted_key(number, field);
        let index = summary
            .series
            .get(number - 1)
            .map(|series| series.index)
            .ok_or_else(|| {
                Error::new(Code::OutOfRange, "the chart has no series with this number")
                    .with_property_wire(property)
            })?;
        match field {
            SeriesField::Name => self.series_names.push((index, text)),
            SeriesField::Values => {
                let text = text.unwrap_or_default();
                if is_range_reference(&text) {
                    return Err(range_refused(property));
                }
                self.series_values
                    .push((index, parse_values(&text, property)?));
            },
            SeriesField::Color => {
                let color = text.map(|text| argb(&text, property)).transpose()?;
                self.series_colors.push((index, color));
            },
        }
        Ok(())
    }

    /// Admit an axis `min` or `max` set; the other bound keeps its value.
    /// Only a numeric axis has bounds.
    #[cfg_attr(
        not(any(feature = "pptx", feature = "xlsx")),
        allow(dead_code, reason = "DOCX charts have no series or axis nodes yet")
    )]
    pub(crate) fn axis_bound(
        &mut self,
        axis: &AxisSummary,
        maximum: bool,
        value: Option<f64>,
    ) -> Result<()> {
        axis.require_numeric(if maximum { "max" } else { "min" })?;
        self.any_axis_bound(axis, maximum, value);
        Ok(())
    }

    /// As [`Self::axis_bound`] for an axis of any kind: charts in binary
    /// workbooks can carry bounds on their category axes too.
    pub(crate) fn any_axis_bound(&mut self, axis: &AxisSummary, maximum: bool, value: Option<f64>) {
        let entry = match self
            .axis_ranges
            .iter_mut()
            .find(|(id, _, _)| *id == axis.id)
        {
            Some(entry) => entry,
            None => {
                self.axis_ranges.push((axis.id, axis.min, axis.max));
                self.axis_ranges
                    .last_mut()
                    .unwrap_or_else(|| unreachable!("pushed"))
            },
        };
        if maximum {
            entry.2 = value;
        } else {
            entry.1 = value;
        }
    }

    /// Apply the edit to a chart part; `None` when nothing changes.
    /// `embedded` says whether the host keeps the chart's data in an
    /// embedded workbook; without one, replaced data is written inline.
    fn apply_plain(mut self, xml: Vec<u8>, embedded: bool) -> Result<Option<Edited>> {
        let extended = litchi_drawingml::chart::chartex::is_chartex(&xml);
        if extended && self.rebuild.is_none() {
            // A warning retry can leave only a frame edit in the host.
            if self.is_empty() {
                return Ok(None);
            }
            let summary = Summary::read(&xml)?;
            self.rebuild(&summary, "chart")?;
        }
        if let Some(spec) = &self.rebuild {
            if !extended {
                self.position_legend(spec.legend());
            }
            if extended && (!self.formats.is_empty() || !self.sources.is_empty()) {
                return Err(not_authored("series"));
            }
            let rest = Self {
                formatting: if extended {
                    None
                } else {
                    self.formatting.take()
                },
                formats: std::mem::take(&mut self.formats),
                sources: std::mem::take(&mut self.sources),
                ..Self::default()
            };
            let Some(mut result) = self.apply_rebuild(&xml, embedded)? else {
                return if rest.is_empty() {
                    Ok(None)
                } else {
                    rest.apply(xml, embedded)
                };
            };
            if !rest.is_empty()
                && let Some(formatted) = rest.apply(result.xml.clone(), embedded)?
            {
                result.xml = formatted.xml;
            }
            return Ok(Some(result));
        }
        if let Some(rebuilt) = self.authored_axis_edit(&xml) {
            return Ok((rebuilt != xml).then_some(Edited {
                xml: rebuilt,
                data_changed: false,
                names_changed: false,
                spec: None,
            }));
        }
        let snapshot = litchi_drawingml::chart::edit::Package::from_xml(xml)
            .map_err(|error| native(error, "chart"))?;
        if let Some(legend) = &snapshot.value().legend
            && legend.layout.is_some()
        {
            self.position_legend(Some(legend.position));
        }
        if let Some(change) = &mut self.formatting {
            change.prepare_plot(snapshot.value())?;
            if change.is_empty() {
                self.formatting = None;
                if self.is_empty() {
                    return Ok(None);
                }
            }
        }
        let mut edit = snapshot.edit();
        if !embedded {
            edit.use_worksheet_spelling();
        }
        if let Some(title) = self.title.take() {
            edit.set_title(title.map(TitleText::from_string))
                .map_err(|error| native(error, "title"))?;
        }
        if let Some(legend) = self.legend.take() {
            edit.set_legend(legend)
                .map_err(|error| native(error, "legend"))?;
        }
        // Remove rule fills against the original cache before values change.
        self.apply_points(&mut edit, true)?;
        let data_changed = self.categories.is_some() || !self.series_values.is_empty();
        let names_changed = !self.series_names.is_empty();
        if let Some(categories) = &self.categories {
            edit.set_categories(categories)
                .map_err(|error| native(error, "categories"))?;
        }
        self.apply_series(&mut edit).map_err(|(key, e)| {
            let error = native(e, key);
            if error.code() == Code::InvalidValue
                && self
                    .formats
                    .iter()
                    .any(|(i, name, _)| *name == key && i.is_none())
            {
                error.caused_by_argument(Code::UnsupportedProperty)
            } else {
                error
            }
        })?;
        for (id, title) in self.axis_titles.drain(..) {
            edit.set_axis_title(id, title.map(TitleText::from_string))
                .map_err(|error| native(error, "title"))?;
        }
        axis::apply(&mut edit, &self.axis_ranges, &self.axis_changes).map_err(|err| {
            if self.axis_ranges.is_empty() {
                axis::error(err, &self.axis_changes)
            } else {
                native(err, "min")
            }
        })?;
        if let Some(change) = self.formatting.take() {
            let chart = edit.value();
            change.check_chart(chart, chart.title.is_some(), chart.legend.is_some())?;
            if change.gap.is_some() || change.labels.is_some() || change.vary.is_some() {
                edit.set_group_style(change.gap, change.labels, change.vary)
                    .map_err(|error| native(error, "preset"))?;
            }
            if let Some(layouts) = &change.layouts {
                edit.update_layouts(&layouts.set, &layouts.reset)
                    .map_err(|error| native(error, change.property()))?;
            }
            if !change.only_layouts() {
                edit.format(&change.format)
                    .map_err(|error| native(error, change.property()))?;
            }
        }
        if (!self.series_values.is_empty() || !self.sources.is_empty())
            && !self.requested.contains(&FormatKey::ColorRule)
            && let Some(rule) = SeriesFormat::color_rule(edit.value())
        {
            self.formats.push((None, "values", rule));
        }
        self.apply_points(&mut edit, false)?;
        let commit = edit.commit().map_err(|error| native(error, "chart"))?;
        if !commit.diagnostics().changed() {
            return Ok(None);
        }
        let snapshot = commit.into_package();
        Ok(Some(Edited {
            xml: snapshot.xml_bytes().to_vec(),
            data_changed,
            names_changed,
            spec: None,
        }))
    }

    /// A worksheet can publish a formatting-only series edit through its
    /// existing drawing transaction, without a second package editor.
    #[cfg(any(feature = "xlsx", feature = "xlsb"))]
    pub(crate) fn worksheet_formats(&self) -> Option<(u32, Vec<SeriesFormat>)> {
        if self.reference.is_some()
            || self.formatting.is_some()
            || !self.axis_changes.is_empty()
            || !self.axis_ranges.is_empty()
        {
            return None;
        }
        let index = self.formats.first()?.0?;
        if !self.series_names.is_empty()
            || !self.series_colors.is_empty()
            || !self.series_values.is_empty()
            || !self.sources.is_empty()
            || self
                .formats
                .iter()
                .any(|(i, _, change)| *i != Some(index) || change.is_point())
        {
            return None;
        }
        Some((index, self.formats.iter().map(|(_, _, f)| *f).collect()))
    }

    pub(crate) fn apply_series(
        &mut self,
        edit: &mut litchi_drawingml::chart::Edit,
    ) -> std::result::Result<(), (&'static str, litchi_drawingml::Error)> {
        for (index, name) in self.series_names.drain(..) {
            edit.set_series_title(index, name.map(TitleText::from_string))
                .map_err(|e| ("name", e))?;
        }
        for (index, values) in &self.series_values {
            edit.set_series_values(*index, values)
                .map_err(|e| ("values", e))?;
        }
        for (index, color) in &self.series_colors {
            edit.set_series_color(*index, *color)
                .map_err(|e| ("color", e))?;
        }
        for source in &self.sources {
            let cache = &source.cache;
            match &cache.formula {
                Some(formula) => edit.set_series_range(
                    source.index,
                    source.target,
                    formula,
                    &cache.points,
                    &cache.formats,
                ),
                None => edit.set_series_data(source.index, source.target, &cache.points, None),
            }
            .map_err(|e| (source.key, e))?;
        }
        if let Some(style) = &self.formatting {
            for (i, &color) in style.slices.iter().enumerate() {
                edit.format_series(None, SeriesFormat::SliceColor(i as u32, color))
                    .map_err(|e| ("preset", e))?;
            }
        }
        for &(index, key, change) in &self.formats {
            if !change.is_point() {
                edit.format_series(index, change).map_err(|e| (key, e))?;
            }
        }
        Ok(())
    }

    fn is_empty(&self) -> bool {
        self.axis_changes.is_empty() && self.axis_ranges.is_empty() && self.only_axis_fields()
    }

    fn only_axis_fields(&self) -> bool {
        self.reference.is_none()
            && self.formatting.is_none()
            && self.title.is_none()
            && self.legend.is_none()
            && self.categories.is_none()
            && self.formats.is_empty()
            && self.sources.is_empty()
            && self.series_names.is_empty()
            && self.series_values.is_empty()
            && self.series_colors.is_empty()
            && self.axis_titles.is_empty()
            && self.rebuild.is_none()
    }

    /// Rebuild the part from the edited spec, after checking that the part
    /// is exactly what its spec writes (so the rebuild loses nothing).
    fn apply_rebuild(mut self, xml: &[u8], embedded: bool) -> Result<Option<Edited>> {
        let parsed = litchi_drawingml::chart::authoring::read(
            xml,
            &litchi_drawingml::chart::Limits::DEFAULT,
        )
        .map_err(|error| parsed(error, "chart part"))?;
        let authored = parsed.is_authored(xml, &litchi_drawingml::chart::Limits::DEFAULT);
        let reason = self.rebuild_format.map(admission::property);
        let original = &parsed.spec;
        let foreign = !authored && original.variant().kind.is_extended();
        let refused_key = foreign.then(|| self.extended_key(reason));
        let mut spec = self.rebuild.unwrap_or_else(|| parsed.spec.clone());
        if let Some(title) = self.title {
            spec = match title {
                Some(title) => spec.with_title(title),
                None => spec.without_title(),
            };
        }
        if let Some(legend) = self.legend {
            spec = spec.with_legend(legend);
        }
        let mut data_changed = self.data_replaced || spec.variant() != original.variant();
        if let Some(categories) = self.categories {
            let series = spec.series().to_vec();
            spec = spec.with_data(categories, series);
            data_changed = true;
        }
        let position = |summary_index: u32, spec: &Spec| -> Option<usize> {
            // Extended charts number series by position; ordinary authored
            // charts write `c:idx` = position too.
            (usize::try_from(summary_index).ok()).filter(|index| *index < spec.series().len())
        };
        let names_changed = !self.series_names.is_empty();
        for (index, name) in self.series_names {
            let index = position(index, &spec).ok_or_else(|| missing_series("name"))?;
            spec.series_mut()[index].name = name.unwrap_or_default();
        }
        for (index, values) in self.series_values {
            let index = position(index, &spec).ok_or_else(|| missing_series("values"))?;
            spec.series_mut()[index].values = values;
            data_changed = true;
        }
        for (index, color) in self.series_colors {
            let index = position(index, &spec).ok_or_else(|| missing_series("color"))?;
            spec.series_mut()[index].color = color;
        }
        for (id, title) in self.axis_titles {
            let category = original.variant().kind.is_extended() && id == 0
                || (!original.variant().kind.is_extended() && id == CATEGORY_AXIS_ID);
            spec = admission::axis_title(spec, category, title)?;
        }
        for (id, min, max) in self.axis_ranges {
            let value_axis = if original.variant().kind.is_extended() {
                1
            } else {
                CATEGORY_AXIS_ID + 1
            };
            if id != value_axis {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "a rebuilt chart sets the range of its value axis only",
                )
                .with_property_wire("min"));
            }
            let appearance = spec.appearance_mut();
            appearance.axis_min = min;
            appearance.axis_max = max;
        }
        if let Some(key) = refused_key {
            // Excel can store series that the authoring model cannot reconstruct.
            // A no-op leaves those bytes alone, including text-form bin values.
            if let Err(error) = spec.validate_appearance()
                && original.validate_appearance().is_ok()
            {
                return Err(admission::invalid_spec(error, &self.requested));
            }
            admission::check(&spec, &self.requested)?;
            admission::extended(&mut spec, &mut self.axis_changes, &mut None)?;
            admission::resolve_palette(&mut spec);
            return if spec == *original {
                extended::patch(xml, original, self.formatting)
            } else {
                Err(admission::cannot_rebuild(key))
            };
        }
        if !self.requested.is_empty() {
            admission::validate(&spec, &self.requested)?;
        }
        admission::extended(&mut spec, &mut self.axis_changes, &mut self.formatting)?;
        axis::validate_spec(&spec, &mut self.axis_changes)?;
        if self.data_replaced && !embedded {
            spec = spec.with_binding(litchi_drawingml::chart::authoring::Binding::Literal);
        }
        let output = if authored {
            spec.to_xml(parsed.external_data.as_deref())
        } else {
            let refused =
                || reason.map_or_else(|| not_authored("chart"), admission::cannot_rebuild);
            Ok(parsed
                .rebuild_with_secondary_axes(xml, &spec)
                .map_err(|_| refused())?
                .ok_or_else(refused)?)
        };
        let rebuilt = output
            .and_then(|xml| {
                if embedded {
                    litchi_drawingml::chart::edit::apply_axis_changes(xml, &self.axis_changes)
                } else {
                    litchi_drawingml::chart::edit::apply_worksheet_axis_changes(
                        xml,
                        &self.axis_changes,
                    )
                }
            })
            .map_err(|error| {
                Error::new(Code::InvalidValue, error.to_string()).with_property_wire("chart")
            })?;
        if rebuilt == xml {
            return Ok(None);
        }
        Ok(Some(Edited {
            xml: rebuilt,
            data_changed,
            names_changed,
            spec: Some(spec),
        }))
    }
}

/// The authored value axis id of an ordinary chart (`litchi-drawingml`'s
/// authoring constants: category 500000001, value 500000002).
const CATEGORY_AXIS_ID: u32 = 500_000_001;

fn missing_series(property: &'static str) -> Error {
    Error::new(Code::PathNotFound, "the series is missing").with_property_wire(property)
}

#[cfg(any(feature = "pptx", feature = "docx"))]
/// Rebuild the spec an authored chart was made from, bound to an embedded
/// workbook's `Sheet1`, when the chart's references are exactly that
/// layout; `None` otherwise. A data edit regenerates the embedded workbook
/// from it so the workbook keeps matching the chart's caches.
pub(crate) fn embedded_spec(xml: &[u8]) -> Option<Spec> {
    use litchi_drawingml::chart::authoring::Binding;
    let mut chart =
        litchi_drawingml::chart::reader::read(xml, &litchi_drawingml::chart::Limits::DEFAULT)
            .ok()?;
    reference::take(&mut chart).ok()?;
    // Recover series order and axis membership exactly as for a rebuild.
    // Only the data and worksheet layout are needed for the embedded file.
    let spec = Spec::of(&chart)
        .ok()?
        .with_appearance(Appearance::default())
        .with_binding(Binding::sheet("Sheet1"));
    let rebuilt = spec.to_chart().ok()?;
    if !same_references(&chart, &rebuilt) {
        return None;
    }
    Some(spec)
}

/// Whether two charts' series refer to the same cells.
#[cfg(any(feature = "pptx", feature = "docx"))]
fn same_references(left: &Chart, right: &Chart) -> bool {
    let formulas = |chart: &Chart| -> Vec<Option<String>> {
        chart
            .plot_area
            .type_groups
            .iter()
            .flat_map(|group| group.common().series.iter())
            .flat_map(|series| {
                [
                    series.values.as_ref(),
                    series.y_values.as_ref(),
                    series.x_values.as_ref(),
                    series.bubble_sizes.as_ref(),
                ]
                .into_iter()
                .map(|data| {
                    data.and_then(|data| data.source_ref.as_ref())
                        .map(|reference| reference.formula.clone())
                })
                .chain(std::iter::once(
                    series
                        .categories
                        .as_ref()
                        .and_then(|data| data.source_ref.as_ref())
                        .map(|reference| reference.formula.clone()),
                ))
                .collect::<Vec<_>>()
            })
            .collect()
    };
    formulas(left) == formulas(right)
}

#[cfg(test)]
#[allow(
    clippy::unwrap_used,
    clippy::expect_used,
    reason = "test assertions panic on failure by design"
)]
mod tests {
    use super::*;

    #[test]
    fn authored_axis_fast_path_excludes_chart_paint() {
        let xml = Spec::new(Variant::new(Kind::Column))
            .with_categories(["A", "B"])
            .with_series(Series::new("Sales", vec![1.0, 2.0]))
            .to_xml(None)
            .unwrap();
        let summary = Summary::read(&xml).unwrap();
        let mut edit = ChartEdit::default();
        edit.format(
            &summary,
            FormatKey::AxisMax,
            "axisMax",
            Some(Scalar::Number(20.0)),
        )
        .unwrap();
        assert!(edit.authored_axis_edit(&xml).is_some());
        let fill = FormatKey::Formatting(formatting::Field::ChartFill);
        edit.format(&summary, fill, "chartFill", Some(Scalar::Text("ABCDEF")))
            .unwrap();
        assert!(edit.authored_axis_edit(&xml).is_none());
        let edited = edit.apply(xml, false).unwrap().unwrap();
        let result = Summary::read(&edited.xml).unwrap();
        assert_eq!(result.format(fill).unwrap().to_string(), "#ABCDEF");
        assert_eq!(result.format(FormatKey::AxisMax).unwrap().to_string(), "20");
    }

    #[test]
    fn drawingml_native_errors_keep_typed_budget_and_replay_codes() {
        let limit = native(
            litchi_drawingml::Error::Limit {
                kind: litchi_drawingml::LimitKind::ChartTextBytes,
                observed: 9,
                maximum: 8,
            },
            "chart",
        );
        assert_eq!(limit.code(), Code::LimitExceeded);

        let invalid = native(
            litchi_drawingml::Error::InvalidLimit {
                kind: litchi_drawingml::LimitKind::ChartTextBytes,
                value: 0,
                maximum: 8,
            },
            "chart",
        );
        assert_eq!(invalid.code(), Code::InvalidArgument);

        let conflict = native(litchi_drawingml::Error::PatchConflict, "chart");
        assert_eq!(conflict.code(), Code::InvalidInput);

        let parsed_limit = parsed(
            litchi_drawingml::Error::Limit {
                kind: litchi_drawingml::LimitKind::ChartexXmlNodes,
                observed: 9,
                maximum: 8,
            },
            "chart part",
        );
        assert_eq!(parsed_limit.code(), Code::LimitExceeded);

        let parsed_invalid = parsed(
            litchi_drawingml::Error::InvalidLimit {
                kind: litchi_drawingml::LimitKind::XmlBytes,
                value: 0,
                maximum: 8,
            },
            "chart part",
        );
        assert_eq!(parsed_invalid.code(), Code::InvalidArgument);

        let parsed_conflict = parsed(litchi_drawingml::Error::PatchConflict, "chart part");
        assert_eq!(parsed_conflict.code(), Code::InvalidInput);
    }

    #[test]
    fn chart_type_names_round_trip() {
        for name in [
            "column",
            "bar",
            "stackedColumn",
            "percentStackedBar",
            "column3d",
            "stackedBar3d",
            "percentStackedColumn3d",
            "pie3d",
            "line3d",
            "area3d",
            "doughnut",
            "scatter",
            "bubble",
            "radar",
            "stock",
            "stackedArea",
            "percentStackedLine",
        ] {
            let variant = parse_variant(name).unwrap();
            assert_eq!(variant_name(variant), name);
        }
        assert_eq!(
            parse_variant("columnStacked").unwrap(),
            parse_variant("stackedColumn").unwrap()
        );
        assert_eq!(parse_variant("donut").unwrap().kind, Kind::Doughnut);
        assert_eq!(
            parse_variant("bogus").unwrap_err().code(),
            Code::InvalidValue
        );
        assert_eq!(parse_variant("combo").unwrap().kind, Kind::Combo);
        assert_eq!(parse_variant("waterfall").unwrap().kind, Kind::Waterfall);
        assert_eq!(parse_variant("boxWhisker").unwrap().kind, Kind::BoxWhisker);
        assert_eq!(
            parse_variant("pieOfPie").unwrap_err().code(),
            Code::UnsupportedCapability
        );
        assert_eq!(
            parse_variant("radar3d").unwrap_err().code(),
            Code::InvalidValue
        );
    }

    #[test]
    fn legend_and_data_grammar() {
        assert_eq!(parse_legend("b").unwrap(), Some(LegendPosition::Bottom));
        assert_eq!(parse_legend("TR").unwrap(), Some(LegendPosition::TopRight));
        assert_eq!(parse_legend("none").unwrap(), None);
        assert!(parse_legend("middle").is_err());
        let data = parse_data("East:1,2,3;West:4,5,6").unwrap();
        assert_eq!(data.len(), 2);
        assert_eq!(data[1].name, "West");
        assert_eq!(data[1].values, vec![4.0, 5.0, 6.0]);
        let single = parse_data("Start:1000,Revenue:500,Cost:-200").unwrap();
        assert_eq!(single.len(), 3);
        let colon = parse_data("Persons (year: 2021):1,2").unwrap();
        assert_eq!(colon[0].name, "Persons (year: 2021)");
        assert!(parse_data("A:1,x").is_err());
        assert!(parse_data("A:").is_err());
        assert_eq!(
            parse_list("Q1, Q2 ,Q3", "categories").unwrap(),
            ["Q1", "Q2", "Q3"]
        );
    }

    fn spec_of(keys: &[(&str, &str)]) -> Result<Spec> {
        let mut props = AddProps::default();
        for (key, value) in keys {
            if *key == "data" {
                props.data = Some(parse_data(value)?);
            } else if let Some(number) = NUMBERED_SERIES.iter().position(|name| name == key) {
                props.numbered_series(number + 1, value)?;
            } else {
                let index = DOTTED_SERIES
                    .iter()
                    .position(|name| name == key)
                    .expect("a series key");
                props.dotted_series(
                    index / SERIES_FIELDS.len() + 1,
                    SERIES_FIELDS[index % SERIES_FIELDS.len()],
                    value,
                )?;
            }
        }
        props.into_spec()
    }

    fn named(spec: &Spec) -> Vec<(&str, &[f64], Option<String>)> {
        spec.series()
            .iter()
            .map(|series| {
                (
                    series.name.as_str(),
                    series.values.as_slice(),
                    series.color.map(|color| color.to_string()),
                )
            })
            .collect()
    }

    #[test]
    fn dotted_series_keys_follow_officecli() {
        assert_eq!(DOTTED_SERIES[0], "series1.name");
        assert_eq!(DOTTED_SERIES[59], "series20.color");
        assert_eq!(dotted_key(7, SeriesField::Values), "series7.values");
        // The corpus form: names, values and colors, in number order
        // whatever the key order.
        let spec = spec_of(&[
            ("series2.name", "Mobile"),
            ("series1.name", "Web"),
            ("series1.values", "50,60"),
            ("series1.color", "#4472c4"),
            ("series2.values", "30, 35"),
            ("series2.color", "80ED7D31"),
        ])
        .unwrap();
        assert_eq!(
            named(&spec),
            [
                ("Web", &[50.0, 60.0][..], Some("4472C4".to_owned())),
                ("Mobile", &[30.0, 35.0][..], Some("80ED7D31".to_owned())),
            ]
        );
        // Values without a name are `Series N`; numbers may skip.
        let spec = spec_of(&[("series3.values", "1,2"), ("series1.values", "3")]).unwrap();
        assert_eq!(
            named(&spec),
            [
                ("Series 1", &[3.0][..], None),
                ("Series 3", &[1.0, 2.0][..], None)
            ]
        );
        // Legacy keys: `Name:values`, or bare values named `Series N`; a
        // dotted name names bare legacy values (OfficeCLI's mixed form).
        let spec = spec_of(&[
            ("series1", "Sales:1,2"),
            ("series2", "3,4"),
            ("series2.name", "Cost"),
            ("series2.color", "C00000"),
        ])
        .unwrap();
        assert_eq!(
            named(&spec),
            [
                ("Sales", &[1.0, 2.0][..], None),
                ("Cost", &[3.0, 4.0][..], Some("C00000".to_owned()))
            ]
        );
        // A color alone colors the Nth series of `data`.
        let spec = spec_of(&[("data", "A:1;B:2"), ("series2.color", "00FF00")]).unwrap();
        assert_eq!(named(&spec)[1].2, Some("00FF00".to_owned()));
        assert_eq!(named(&spec)[0].2, None);
    }

    #[test]
    fn dotted_series_refusals_name_their_key() {
        let refused = |keys: &[(&str, &str)]| {
            let error = spec_of(keys).unwrap_err();
            (error.code(), error.property_wire().map(str::to_owned))
        };
        // A name without values.
        assert_eq!(
            refused(&[("series1.name", "Web")]),
            (Code::MissingProperty, Some("series1.values".into()))
        );
        // Mixing data with series definitions stays refused.
        assert_eq!(
            refused(&[
                ("data", "A:1"),
                ("series1.name", "Web"),
                ("series1.values", "1")
            ]),
            (Code::InvalidArgument, Some("data".into()))
        );
        // Two assignments of one part of a series.
        assert_eq!(
            refused(&[("series1", "A:1"), ("series1.values", "2")]),
            (Code::InvalidArgument, Some("series1.values".into()))
        );
        assert_eq!(
            refused(&[("series1", "A:1"), ("series1.name", "B")]),
            (Code::InvalidArgument, Some("series1.name".into()))
        );
        // A color for a series nothing defines.
        assert_eq!(
            refused(&[("series1.values", "1"), ("series2.color", "FF0000")]),
            (Code::InvalidValue, Some("series2.color".into()))
        );
        assert_eq!(
            refused(&[("data", "A:1"), ("series2.color", "FF0000")]),
            (Code::InvalidValue, Some("series2.color".into()))
        );
        // Only colors: the chart still has no data.
        assert_eq!(
            refused(&[("series1.color", "FF0000")]),
            (Code::MissingProperty, Some("data".into()))
        );
        // Bad values and colors.
        assert_eq!(
            refused(&[("series1.values", "1,x")]),
            (Code::InvalidValue, Some("series1.values".into()))
        );
        assert_eq!(
            refused(&[("series1.values", "1"), ("series1.color", "red")]),
            (Code::InvalidValue, Some("series1.color".into()))
        );
        // A cell range is OfficeCLI's reference form, not authored yet.
        for range in ["Sheet1!B2:B13", "B2:B13", "$B$2:$B$13"] {
            assert_eq!(
                refused(&[("series1.values", range)]),
                (Code::UnsupportedCapability, Some("series1.values".into()))
            );
        }
        assert_eq!(
            refused(&[("series4", "Sheet1!B2:B13")]),
            (Code::UnsupportedCapability, Some("series4".into()))
        );
        // `Q1:40` is a name and a value, not a range.
        assert!(!is_range_reference("Q1:40"));
        assert!(!is_range_reference("1,2,3"));
    }

    #[test]
    fn dotted_series_sets_select_series_by_number() {
        let xml = AddProps {
            data: Some(parse_data("East:1,2;West:3,4").unwrap()),
            ..AddProps::default()
        }
        .into_spec()
        .unwrap()
        .to_xml(None)
        .unwrap();
        let summary = Summary::read(&xml).unwrap();
        let mut edit = ChartEdit::default();
        edit.dotted_series(&summary, 2, SeriesField::Name, Some("North".into()))
            .unwrap();
        edit.dotted_series(&summary, 1, SeriesField::Values, Some("7,8".into()))
            .unwrap();
        let error = edit
            .dotted_series(&summary, 3, SeriesField::Name, Some("x".into()))
            .unwrap_err();
        assert_eq!(
            (error.code(), error.property_wire()),
            (Code::OutOfRange, Some("series3.name"))
        );
        let edited = edit.apply(xml, true).unwrap().unwrap();
        let after = Summary::read(&edited.xml).unwrap();
        assert_eq!(after.series[1].name.as_deref(), Some("North"));
        assert_eq!(after.series[0].values, [7.0, 8.0]);
    }

    #[test]
    fn summaries_and_edits_follow_the_chart() {
        let spec = AddProps {
            variant: Some(parse_variant("stackedBar").unwrap()),
            title: Some("Sales".into()),
            legend: Some(Some(LegendPosition::Right)),
            categories: Some(vec!["Q1".into(), "Q2".into()]),
            data: Some(parse_data("East:1,2;West:3,4").unwrap()),
            category_axis_title: Some("Quarter".into()),
            value_axis_title: None,
            ..AddProps::default()
        }
        .into_spec()
        .unwrap()
        .with_binding(litchi_drawingml::chart::authoring::Binding::sheet("Sheet1"));
        let xml = spec.to_xml(Some("rId1")).unwrap();
        let summary = Summary::read(&xml).unwrap();
        assert_eq!(summary.chart_type().as_deref(), Some("stackedBar"));
        assert_eq!(summary.title.as_deref(), Some("Sales"));
        assert_eq!(legend_name(summary.legend), "right");
        assert_eq!(summary.categories().unwrap(), ["Q1", "Q2"]);
        assert_eq!(summary.series[1].name.as_deref(), Some("West"));
        let category = summary.axis(Role::Category).unwrap();
        assert_eq!(category.title.as_deref(), Some("Quarter"));
        #[cfg(any(feature = "pptx", feature = "docx"))]
        assert!(embedded_spec(&xml).is_some());

        let edited = ChartEdit {
            title: Some(None),
            legend: Some(None),
            series_values: vec![(1, vec![9.0, 8.0, 7.0])],
            categories: Some(vec!["A".into(), "B".into(), "C".into()]),
            axis_titles: vec![(category.id, Some("Period".into()))],
            ..ChartEdit::default()
        }
        .apply(xml.clone(), true)
        .unwrap()
        .unwrap();
        assert!(edited.data_changed);
        let after = Summary::read(&edited.xml).unwrap();
        assert_eq!(after.title, None);
        assert_eq!(after.legend, None);
        assert_eq!(after.series[1].values, vec![9.0, 8.0, 7.0]);
        assert_eq!(
            after.axis(Role::Category).unwrap().title.as_deref(),
            Some("Period")
        );
        // The workbook layout still matches, but series 0 now has fewer
        // points than the categories: the spec rebuild reflects the chart.
        #[cfg(any(feature = "pptx", feature = "docx"))]
        assert!(embedded_spec(&edited.xml).is_some());
        // An exact no-op.
        assert!(ChartEdit::default().apply(xml, true).unwrap().is_none());
    }
}
