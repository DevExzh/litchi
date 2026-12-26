//! Axis settings of XLS charts, on the chart and on its axis nodes.
use super::line::{self, Place};
use super::{Entry, PropSpec, Target, Value, fail, invalid, refused, text, trim};
use crate::format::biff_chart::{AxisKey, ChartKey};
use crate::registry::{Access, Constraint};
use crate::value::{Scalar, Tokens, ValueType};
use crate::{Code, Result};
use litchi_xls::Formatting;
use litchi_xls::builder::Chart;
use litchi_xls::chart::{
    AxisChange as Change, AxisCrossing, AxisKind, AxisSettings, ChartDetails, LineChange,
    LineTarget, PlotChange,
};

type Row = (AxisKey, &'static str, ValueType, bool);

/// Settings of a chart, with whether `get` reports them.
pub(super) const CHART: [Row; 19] = [
    (AxisKey::CatVisible, "catAxisVisible", ValueType::Bool, true),
    (AxisKey::ValVisible, "valAxisVisible", ValueType::Bool, true),
    (AxisKey::Visible, "axisVisible", ValueType::Bool, false),
    (AxisKey::Line, "axisLine", ValueType::Text, false),
    (AxisKey::CatLine, "catAxisLine", ValueType::Text, false),
    (AxisKey::ValLine, "valAxisLine", ValueType::Text, false),
    (AxisKey::Major, "majorTickMark", ValueType::Text, true),
    (AxisKey::Minor, "minorTickMark", ValueType::Text, true),
    (AxisKey::Labels, "tickLabelPos", ValueType::Text, true),
    (AxisKey::Crosses, "crosses", ValueType::Text, true),
    (AxisKey::CrossesAt, "crossesAt", ValueType::Number, true),
    (AxisKey::Between, "crossBetween", ValueType::Text, true),
    (AxisKey::LogBase, "logBase", ValueType::Number, true),
    (AxisKey::Format, "axisNumFmt", ValueType::Text, true),
    (AxisKey::Rotation, "labelRotation", ValueType::Number, true),
    (AxisKey::Offset, "labelOffset", ValueType::Number, true),
    (AxisKey::Skip, "tickLabelSkip", ValueType::Number, true),
    (AxisKey::ChartBorder, "chartborder", ValueType::Text, false),
    (AxisKey::PlotBorder, "plotborder", ValueType::Text, false),
];

/// Settings of one axis.
pub(super) const AXIS: [Row; 4] = [
    (AxisKey::Visible, "visible", ValueType::Bool, true),
    (AxisKey::Format, "format", ValueType::Text, true),
    (AxisKey::LogBase, "logBase", ValueType::Number, true),
    (AxisKey::Rotation, "labelRotation", ValueType::Number, true),
];

const fn keys<const N: usize>(rows: &[Row; N]) -> [(AxisKey, bool); N] {
    let mut keys = [(AxisKey::Visible, false); N];
    let mut i = 0;
    while i < N {
        keys[i] = (rows[i].0, rows[i].3);
        i += 1;
    }
    keys
}

/// The keys of the tables, without the names that only the registry needs.
static CHART_KEYS: [(AxisKey, bool); CHART.len()] = keys(&CHART);
static AXIS_KEYS: [(AxisKey, bool); AXIS.len()] = keys(&AXIS);

pub(super) const fn row(row: &Row) -> Entry<ChartKey> {
    let mut spec = PropSpec::new(row.1, row.2);
    spec.access.get = row.3;
    Entry {
        spec,
        access: Access::Set(ChartKey::Axis(row.0)),
        constraint: Constraint::None,
        clear: false,
    }
}

static TICKS: Tokens = Tokens::new(
    "TickMark",
    &["none", "in", "out", "cross"],
    &[("inside", 1), ("outside", 2)],
);
static LABELS: Tokens = Tokens::new("TickLabelPosition", &["none", "low", "high", "nextTo"], &[]);
static CROSSES: Tokens = Tokens::new("AxisCrossMode", &["autoZero", "max", "min"], &[]);
static BETWEEN: Tokens = Tokens::new("AxisCrossBetween", &["midCat", "between"], &[]);
static SCALES: Tokens = Tokens::new(
    "logBase",
    &["linear", "log"],
    &[
        ("false", 0),
        ("no", 0),
        ("none", 0),
        ("true", 1),
        ("yes", 1),
    ],
);
/// The first axis of a kind belongs to the primary group.
fn primary(chart: &Chart, kind: AxisKind) -> Option<usize> {
    chart.axes.iter().position(|a| a.kind == kind)
}

fn format_code(formats: &Formatting, id: u16) -> Option<Value<'static>> {
    let code = match formats.number_format(id) {
        Some(format) => format.code(),
        None => litchi_sheet::number_format::builtin(u32::from(id))?,
    };
    Some(super::super::owned(code.to_owned()))
}

/// One value of an axis.
#[inline(never)]
fn setting(
    key: AxisKey,
    axis: &AxisSettings,
    formats: Option<&Formatting>,
) -> Option<Value<'static>> {
    let token =
        |tokens: &'static Tokens, i: u8| tokens.values().get(usize::from(i)).map(|name| text(name));
    let number = |n: u16| Value::number(f64::from(n));
    match key {
        AxisKey::Visible | AxisKey::CatVisible | AxisKey::ValVisible => {
            Some(Value::Bool(axis.visible))
        },
        AxisKey::Major => token(&TICKS, axis.ticks?[0]),
        AxisKey::Minor => token(&TICKS, axis.ticks?[1]),
        AxisKey::Labels => token(&LABELS, axis.ticks?[2]),
        AxisKey::Crosses => match axis.crossing? {
            AxisCrossing::Automatic => token(&CROSSES, 0),
            AxisCrossing::Maximum => token(&CROSSES, 1),
            AxisCrossing::At(_) => None,
        },
        AxisKey::CrossesAt => match axis.crossing? {
            AxisCrossing::At(n) => Value::number(n),
            _ => None,
        },
        AxisKey::Between => token(&BETWEEN, u8::from(axis.between?)),
        AxisKey::LogBase => Value::number(axis.log_base?),
        AxisKey::Format => format_code(formats?, axis.number_format?),
        AxisKey::Rotation => Value::number(axis.rotation?),
        AxisKey::Offset => number(axis.label_offset?),
        AxisKey::Skip => number(axis.label_interval?),
        AxisKey::Line
        | AxisKey::CatLine
        | AxisKey::ValLine
        | AxisKey::ChartBorder
        | AxisKey::PlotBorder => None,
    }
}

/// The axes of a chart that its keys name, with the axis that a node selects.
struct Axes {
    selected: Option<usize>,
    category: Option<usize>,
    value: Option<usize>,
}

impl Axes {
    fn new(chart: &Chart, selected: Option<usize>) -> Self {
        Self {
            selected,
            category: primary(chart, AxisKind::CategoryOrHorizontal),
            value: primary(chart, AxisKind::ValueOrVertical),
        }
    }

    /// Whether a key applies to the axis at `i`. The crossing of the value
    /// axis is stored on the category axis.
    fn take(&self, key: AxisKey, i: usize, axis: &AxisSettings, series: bool) -> bool {
        let i = Some(i);
        match key {
            _ if self.selected.is_some() => i == self.selected,
            AxisKey::Major | AxisKey::Minor | AxisKey::Labels => axis.visible && !series,
            AxisKey::Visible | AxisKey::Rotation | AxisKey::Line => {
                i == self.category || i == self.value
            },
            AxisKey::ValVisible | AxisKey::ValLine | AxisKey::LogBase | AxisKey::Format => {
                i == self.value
            },
            _ => i == self.category,
        }
    }

    /// The axes of a key in chart order, or none without a primary pair.
    fn of<'a>(
        &'a self,
        key: AxisKey,
        chart: &'a Chart,
        details: &'a ChartDetails,
    ) -> impl Iterator<Item = (usize, &'a AxisSettings)> {
        let paired = self.selected.is_some() || (self.category.is_some() && self.value.is_some());
        let axes = chart.axes.iter().zip(&details.axes).enumerate();
        axes.filter(move |&(i, (axis, settings))| {
            paired && self.take(key, i, settings, axis.kind == AxisKind::Series)
        })
        .map(|(i, (_, settings))| (i, settings))
    }
}

/// Append the values of the axis keys of a chart, in table order. A key has
/// a value when all of its axes agree.
#[inline(never)]
pub(in super::super) fn chart_values(
    values: &mut Vec<Option<Value<'static>>>,
    chart: &Chart,
    details: &ChartDetails,
    formats: Option<&Formatting>,
) {
    let axes = Axes::new(chart, None);
    for &(key, read) in &CHART_KEYS {
        if !read {
            values.push(None);
            continue;
        }
        let mut found = axes.of(key, chart, details).map(|(_, axis)| axis);
        let first = found.next();
        let value = first.and_then(|axis| setting(key, axis, formats));
        let same = first.is_some_and(|first| found.all(|axis| agree(key, first, axis)));
        values.push(value.filter(|_| same));
    }
}

/// Whether a key with several axes reports the same value for two of them.
fn agree(key: AxisKey, a: &AxisSettings, b: &AxisSettings) -> bool {
    let tick = |i: usize| a.ticks.map(|v| v[i]) == b.ticks.map(|v| v[i]);
    match key {
        AxisKey::Major => tick(0),
        AxisKey::Minor => tick(1),
        AxisKey::Labels => tick(2),
        _ => a.rotation == b.rotation,
    }
}

#[inline(never)]
pub(in super::super) fn axis_values(
    values: &mut Vec<Option<Value<'static>>>,
    settings: Option<&AxisSettings>,
    formats: Option<&Formatting>,
) {
    for &(key, _) in &AXIS_KEYS {
        values.push(settings.and_then(|axis| setting(key, axis, formats)));
    }
}

pub(super) fn log_base(value: Scalar<'_>) -> Result<bool> {
    let n = match value {
        Scalar::Bool(on) => return Ok(on),
        Scalar::Text(s) => match SCALES.index(trim(s)) {
            Some(i) => return Ok(i == 1),
            None => crate::value::parse_number(s).unwrap_or(0.0),
        },
        Scalar::Number(n) => n,
        Scalar::Int(n) => n as f64,
        _ => 0.0,
    };
    if !(2.0..=1000.0).contains(&n) {
        return Err(fail(
            Code::InvalidValue,
            "logBase must be between 2 and 1000, or linear to disable logarithmic scaling",
        ));
    }
    if n != 10.0 {
        return Err(fail(
            Code::UnsupportedProperty,
            "use base 10 or linear for the axis of an XLS chart",
        ));
    }
    Ok(true)
}

#[cold]
#[inline(never)]
pub(super) fn missing() -> crate::Error {
    fail(
        Code::UnsupportedProperty,
        "the chart has no applicable axis",
    )
}

/// Set a key on one axis, or on the axes that it applies to.
#[inline(never)]
pub(super) fn apply(
    target: &mut Target<'_>,
    key: ChartKey,
    value: Scalar<'_>,
    selected: Option<usize>,
) -> Result<()> {
    let (chart, details) = target.edit.chart(target.location).map_err(refused)?;
    let source = match value {
        Scalar::Text(s) | Scalar::Token(s) => trim(s),
        _ => "",
    };
    let number = match value {
        Scalar::Number(n) => n,
        Scalar::Int(n) => n as f64,
        _ => f64::NAN,
    };
    let on = match value {
        Scalar::Bool(on) => on,
        _ => false,
    };
    let axes = Axes::new(&chart, selected);
    let single = || selected.or(axes.value).ok_or_else(missing);
    let for_labels = matches!(key, ChartKey::Axis(AxisKey::Rotation | AxisKey::Format));
    // A second axis of this kind with categories is a secondary category axis.
    let bare = |i: usize| {
        let axis = chart.axes.iter().zip(&details.axes).nth(i);
        Some(i) != axes.category
            && axis.is_some_and(|(axis, s)| {
                axis.kind == AxisKind::CategoryOrHorizontal && s.between.is_some() && !s.text_format
            })
    };
    if for_labels && selected.is_some_and(bare) {
        return Err(fail(
            Code::UnsupportedProperty,
            "Excel shows no labels on this axis; format them in Excel first",
        ));
    }
    let token = |tokens: &Tokens| tokens.index(source).ok_or_else(invalid);
    let integer = |max: f64| {
        (number.fract() == 0.0 && (0.0..=max).contains(&number))
            .then_some(number as u16)
            .ok_or_else(invalid)
    };
    let key = match key {
        ChartKey::Gridlines | ChartKey::MinorGridlines => {
            let axis = single()?;
            let line = match value {
                Scalar::Bool(true) => LineChange::Automatic,
                Scalar::Bool(false) => LineChange::None,
                _ => line::parse(source, Place::Axis)?,
            };
            let place = if key == ChartKey::Gridlines {
                LineTarget::MajorGridlines(axis)
            } else {
                LineTarget::MinorGridlines(axis)
            };
            return target.plot(PlotChange::Line(place, line));
        },
        ChartKey::Axis(key) => key,
        _ => return Err(invalid()),
    };
    let change = match key {
        AxisKey::Visible | AxisKey::CatVisible | AxisKey::ValVisible => Change::Visible(on),
        AxisKey::Major => Change::MajorTick(token(&TICKS)? as u8),
        AxisKey::Minor => Change::MinorTick(token(&TICKS)? as u8),
        AxisKey::Labels => Change::Labels(token(&LABELS)? as u8),
        AxisKey::Crosses => Change::Crossing(match token(&CROSSES)? {
            0 => AxisCrossing::Automatic,
            1 => AxisCrossing::Maximum,
            _ => {
                return Err(fail(
                    Code::UnsupportedProperty,
                    "use autoZero or max for an XLS chart, or crossesAt with the lowest value",
                ));
            },
        }),
        AxisKey::CrossesAt if number.is_nan() => return Err(invalid()),
        AxisKey::CrossesAt => Change::Crossing(AxisCrossing::At(number)),
        AxisKey::Between => Change::Between(token(&BETWEEN)? == 1),
        AxisKey::LogBase => Change::Logarithmic(log_base(value)?),
        AxisKey::Format => {
            let code = match value {
                Scalar::Text(s) => s,
                _ => "",
            };
            if code.is_empty() || code.encode_utf16().take(256).count() > 255 {
                return Err(fail(
                    Code::InvalidValue,
                    "an axis number format must be 1 to 255 UTF-16 code units",
                ));
            }
            let axis = single()?;
            let edit = &mut *target.edit;
            return edit
                .set_chart_axis_number_format(target.location, axis, code)
                .map_err(refused);
        },
        AxisKey::Rotation => {
            if !(-90.0..=90.0).contains(&number) {
                return Err(invalid());
            }
            if number.fract() != 0.0 {
                return Err(fail(
                    Code::UnsupportedProperty,
                    "use whole degrees for the labels of an XLS chart axis",
                ));
            }
            Change::Rotation(number as i8)
        },
        AxisKey::Offset => Change::LabelOffset(integer(1000.0)?),
        AxisKey::Skip => {
            let n = integer(65_535.0)?;
            if n == 0 {
                return Err(fail(
                    Code::InvalidValue,
                    "tickLabelSkip must be an integer from 1 to 65535",
                ));
            }
            if n > 31_999 {
                return Err(fail(
                    Code::UnsupportedProperty,
                    "an XLS chart axis skips at most 31999 labels",
                ));
            }
            Change::LabelInterval(n)
        },
        AxisKey::Line | AxisKey::CatLine | AxisKey::ValLine => {
            let line = line::parse(source, Place::Axis)?;
            // Excel shows an axis again when it has a line.
            let mut found = found(axes.of(key, &chart, &details))?;
            found.retain(|(_, axis)| axis.visible);
            if found.is_empty() && line != LineChange::None {
                return Err(fail(
                    Code::UnsupportedProperty,
                    "a hidden axis has no line; show the axis first",
                ));
            }
            for (axis, _) in found {
                target.plot(PlotChange::Line(LineTarget::Axis(axis), line))?;
            }
            return Ok(());
        },
        AxisKey::ChartBorder | AxisKey::PlotBorder => {
            let place = if key == AxisKey::ChartBorder {
                LineTarget::Chart
            } else {
                LineTarget::Plot
            };
            return target.plot(PlotChange::Line(place, line::parse(source, Place::Border)?));
        },
    };
    for (axis, _) in found(axes.of(key, &chart, &details))? {
        target.plot(PlotChange::Axis(axis, change))?;
    }
    Ok(())
}

fn found<'a>(
    axes: impl Iterator<Item = (usize, &'a AxisSettings)>,
) -> Result<Vec<(usize, &'a AxisSettings)>> {
    let axes: Vec<_> = axes.collect();
    if axes.is_empty() {
        return Err(missing());
    }
    Ok(axes)
}
