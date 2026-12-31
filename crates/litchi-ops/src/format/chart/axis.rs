//! Shared chart-axis registry, OfficeCLI shorthand and readback.
use super::{
    Axis, AxisSummary, AxisType, ChartEdit, Code, Error, PropSpec, Result, Role, Scalar, Summary,
    ValueType, gridline, invalid, rgb, text_value,
};
use crate::node::Value;
use crate::registry::{self, Access, Entry};
use crate::value::Tokens;
use litchi_drawingml::chart::{
    axis::{AxisCrossBetween, AxisCrossMode, BuiltInUnit},
    edit::AxisChange as Change,
    types::{AxisOrientation, AxisPosition, TickLabelPosition, TickMark},
};

const fn property(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.set = true;
    spec.admission.clear = matches!(name.as_bytes(), b"title" | b"min" | b"max");
    spec
}

pub(crate) const PROPS: &[PropSpec] = &[
    PropSpec::new("role", ValueType::Text),
    property("title", ValueType::Text),
    property("min", ValueType::Number),
    property("max", ValueType::Number),
    property("visible", ValueType::Bool),
    property("majorGridlines", ValueType::Bool),
    property("minorGridlines", ValueType::Bool),
    property("majorUnit", ValueType::Number),
    property("minorUnit", ValueType::Number),
    property("format", ValueType::Text),
    property("logBase", ValueType::Number),
    property("labelRotation", ValueType::Number),
    property("dispUnits", ValueType::Text),
    PropSpec::new("axisMin", ValueType::Number),
    PropSpec::new("axisMax", ValueType::Number),
    PropSpec::new("axisNumFmt", ValueType::Text),
    PropSpec::new("axisOrientation", ValueType::Text),
    PropSpec::new("axisTitle", ValueType::Text),
    PropSpec::new("axisFont", ValueType::Text),
    PropSpec::new("labelOffset", ValueType::Number),
    PropSpec::new("tickLabelSkip", ValueType::Number),
];

/// Use the registry's case-insensitive order over the existing read table.
pub(crate) const fn order<const N: usize>(props: &[PropSpec]) -> [usize; N] {
    let mut names = [""; N];
    let mut i = 0;
    while i < N {
        names[i] = props[i].name;
        i += 1;
    }
    registry::sorted(names)
}

pub(crate) fn lookup(props: &[PropSpec], order: &[usize], name: &str) -> Option<usize> {
    let k = order
        .binary_search_by(|&i| registry::compare(props[i].name, name).cmp(&0))
        .ok()?;
    Some(order[k])
}

pub(crate) fn resolve(
    name: &str,
    axis: &AxisSummary,
    assigned: &mut super::Assigned,
) -> Result<Entry<usize>> {
    const ORDER: [usize; PROPS.len()] = order(PROPS);
    let i = lookup(PROPS, &ORDER, name).ok_or_else(|| {
        Error::new(Code::UnsupportedProperty, "the axis has no such property")
            .with_property_wire(name.to_owned())
    })?;
    let spec = PROPS[i];
    if axis.kind.is_none() {
        assigned.assign(i, spec.name, name)?;
    }
    let mut entry = Entry::read(spec);
    if spec.access.set {
        entry.access = Access::Set(i);
    }
    entry.clear = spec.admission.clear;
    Ok(input(&entry))
}

/// The axis shortcuts shared by all classic chart hosts.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Key {
    CatAxisVisible,
    ValAxisVisible,
    AxisVisible,
    AxisLine,
    CatAxisLine,
    ValAxisLine,
    AxisPosition,
    MajorTickMark,
    MinorTickMark,
    TickLabelPos,
    Crosses,
    CrossesAt,
    CrossBetween,
    MinorUnit,
    LogBase,
    AxisFont,
    AxisNumFmt,
    AxisOrientation,
    LabelRotation,
    LabelOffset,
    TickLabelSkip,
    DispUnits,
    MajorGridlines,
    MinorGridlines,
    MajorUnit,
}
impl Key {
    pub(super) const fn name(self) -> &'static str {
        match self {
            Self::MajorGridlines => "majorGridlines",
            Self::MinorGridlines => "minorGridlines",
            Self::MajorUnit => "majorUnit",
            _ => super::extra(super::SERIES_KEYS + self as usize).1.name,
        }
    }
}

/// Keep boolean switches distinct from numeric inputs until the scale is parsed.
pub(crate) fn input<S: Copy>(entry: &Entry<S>) -> Entry<S> {
    let mut entry = *entry;
    entry.spec.ty = input_type(entry.spec);
    entry
}

pub(crate) fn input_type(spec: PropSpec) -> ValueType {
    if spec.name == "logBase"
        || (matches!(spec.ty, ValueType::Number)
            && spec.name.contains('.')
            && super::layout::is_layout_key(spec.name))
    {
        ValueType::Scalar
    } else {
        spec.ty
    }
}

fn log_base(value: Scalar<'_>) -> Result<Option<f64>> {
    let n = match value {
        Scalar::Bool(on) => return Ok(on.then_some(10.0)),
        Scalar::Text(text) => match text.trim().to_ascii_lowercase().as_str() {
            "true" | "yes" | "log" => return Ok(Some(10.0)),
            "false" | "none" | "linear" | "no" => return Ok(None),
            _ => crate::value::parse_number(text).ok(),
        },
        Scalar::Number(n) => Some(n),
        Scalar::Int(n) => Some(n as f64),
        _ => None,
    };
    match n {
        Some(n @ 2.0..=1000.0) => Ok(Some(n)),
        _ => Err(invalid(
            "logBase must be between 2 and 1000, or linear to disable logarithmic scaling",
            "logBase",
        )),
    }
}

fn roles(key: Key, v: &Change) -> &'static [Role] {
    match key {
        Key::CatAxisVisible | Key::CatAxisLine | Key::LabelOffset | Key::TickLabelSkip => {
            &[Role::Category]
        },
        Key::AxisPosition
            if matches!(
                v,
                Change::Position(AxisPosition::Top | AxisPosition::Bottom)
            ) =>
        {
            &[Role::Category]
        },
        Key::AxisVisible
        | Key::AxisLine
        | Key::AxisFont
        | Key::LabelRotation
        | Key::MajorTickMark
        | Key::MinorTickMark
        | Key::TickLabelPos => &[Role::Category, Role::Value],
        _ => &[Role::Value],
    }
}

pub(super) fn parse(key: Key, value: Option<Scalar<'_>>) -> Result<Change> {
    let bad = || invalid("invalid chart axis property", key.name());
    let v = value.ok_or_else(bad)?;
    let num = || match v {
        Scalar::Number(n) => Ok(n),
        Scalar::Int(n) => Ok(n as f64),
        _ => Err(bad()),
    };
    let text = match v {
        Scalar::Text(t) | Scalar::Token(t) => t,
        _ => "",
    };
    // The canonical tokens come from the writer. Only OfficeCLI aliases live here.
    macro_rules! token {
        ($ty:ident, [$($name:ident),+], $aliases:expr) => {{
            const TOKENS: Tokens = Tokens::new(stringify!($ty), &[$($ty::$name.xml_value()),+], $aliases);
            [$($ty::$name),+][TOKENS.index(text).ok_or_else(bad)?]
        }};
    }
    let flag = matches!(v, Scalar::Bool(true));
    Ok(match key {
        Key::AxisVisible | Key::CatAxisVisible | Key::ValAxisVisible => Change::Visible(flag),
        Key::MajorGridlines => Change::MajorGridlines(flag),
        Key::MinorGridlines => Change::MinorGridlines(flag),
        Key::MajorUnit | Key::MinorUnit => {
            let n = num()?;
            if n <= 0.0 {
                return Err(bad());
            }
            if key == Key::MajorUnit {
                Change::MajorUnit(n)
            } else {
                Change::MinorUnit(n)
            }
        },
        Key::LogBase => Change::LogBase(log_base(v)?),
        Key::AxisNumFmt => {
            if text.is_empty() || text.encode_utf16().take(256).count() > 255 {
                return Err(invalid(
                    "an axis number format must be 1 to 255 UTF-16 code units",
                    key.name(),
                ));
            }
            Change::Format(text.to_owned())
        },
        Key::AxisOrientation => Change::Orientation(token!(
            AxisOrientation,
            [MinMax, MaxMin],
            &[("false", 0), ("true", 1)]
        )),
        Key::MajorTickMark | Key::MinorTickMark => {
            let tick = token!(
                TickMark,
                [In, Out, Cross, None],
                &[("inside", 0), ("outside", 1)]
            );
            if key == Key::MajorTickMark {
                Change::MajorTick(tick)
            } else {
                Change::MinorTick(tick)
            }
        },
        Key::AxisPosition if text.eq_ignore_ascii_case("nextTo") => {
            return Err(super::admission::unsupported(
                key.name(),
                "nextTo positions tick labels, not the axis",
            ));
        },
        Key::AxisPosition => Change::Position(token!(
            AxisPosition,
            [Bottom, Left, Right, Top],
            &[("bottom", 0), ("left", 1), ("right", 2), ("top", 3)]
        )),
        Key::TickLabelPos => {
            Change::TickLabels(token!(TickLabelPosition, [High, Low, NextTo, None], &[]))
        },
        Key::Crosses => Change::Crosses(token!(AxisCrossMode, [AutoZero, Max, Min], &[])),
        Key::CrossesAt => Change::CrossesAt(num()?),
        Key::CrossBetween => {
            Change::CrossBetween(token!(AxisCrossBetween, [Between, MidCategory], &[]))
        },
        Key::DispUnits if text.trim().eq_ignore_ascii_case("none") => Change::DisplayUnits(None),
        Key::DispUnits => Change::DisplayUnits(Some(token!(
            BuiltInUnit,
            [
                Hundreds,
                Thousands,
                TenThousands,
                HundredThousands,
                Millions,
                TenMillions,
                HundredMillions,
                Billions,
                Trillions
            ],
            &[
                ("10000", 2),
                ("100000", 3),
                ("10000000", 5),
                ("100000000", 6)
            ]
        ))),
        Key::LabelOffset | Key::TickLabelSkip => {
            let n = num()?;
            if n.fract() != 0.0 {
                return Err(bad());
            }
            match key {
                Key::LabelOffset if (0.0..=1000.0).contains(&n) => Change::LabelOffset(n as u32),
                Key::TickLabelSkip if (1.0..=65535.0).contains(&n) => {
                    Change::TickLabelSkip(n as u32)
                },
                Key::TickLabelSkip => {
                    return Err(invalid(
                        "tickLabelSkip must be an integer from 1 to 65535",
                        key.name(),
                    ));
                },
                _ => return Err(bad()),
            }
        },
        Key::LabelRotation => {
            let n = num()?;
            if !(-90.0..=90.0).contains(&n) {
                return Err(bad());
            }
            Change::Rotation((n * 60_000.0).round() as i32)
        },
        Key::AxisLine | Key::CatAxisLine | Key::ValAxisLine => {
            Change::Line(match gridline(text, key.name())? {
                None => None,
                Some(Some(line)) => Some(line),
                _ => return Err(bad()),
            })
        },
        Key::AxisFont
            if !text.contains(':') && !text.trim().is_empty() && text.parse::<f64>().is_err() =>
        {
            Change::Font(None, None, Some(text.to_owned()))
        },
        Key::AxisFont => {
            let mut fields = text.split(':').map(str::trim);
            let mut next = || fields.next().filter(|s| !s.is_empty());
            let size = next()
                .map(|s| {
                    crate::value::parse_number(s)
                        .ok()
                        .filter(|n| (1.0..=4000.0).contains(n))
                        .map(|n| (n * 100.0).round() as u32)
                        .ok_or_else(bad)
                })
                .transpose()?;
            let color = next().map(|s| rgb(s, key.name())).transpose()?;
            let name = next().map(str::to_owned);
            if fields.next().is_some() || (size.is_none() && color.is_none() && name.is_none()) {
                return Err(bad());
            }
            Change::Font(size, color, name)
        },
    })
}

fn unsupported(key: &'static str) -> Error {
    Error::new(
        Code::UnsupportedCapability,
        "the chart has no applicable axis",
    )
    .with_property_wire(key)
}

fn inapplicable(key: &'static str, kind: AxisType) -> Error {
    let name = match kind {
        AxisType::Category => "category",
        AxisType::Date => "date",
        AxisType::Series => "series",
        AxisType::Value => "value",
    };
    Error::new(
        Code::UnsupportedCapability,
        format!("{key} does not apply to a {name} axis"),
    )
    .with_property_wire(key)
}

impl AxisSummary {
    pub(crate) fn require_numeric(&self, key: &'static str) -> Result<()> {
        match self.kind {
            Some(AxisType::Value) => Ok(()),
            Some(kind) => Err(inapplicable(key, kind)),
            None if self.role == Role::Value => Ok(()),
            None => Err(super::admission::unsupported(
                key,
                "a category axis does not have numeric bounds",
            )),
        }
    }

    fn check(&self, key: &'static str, change: &Change) -> Result<()> {
        let kind = self.kind.ok_or_else(|| unsupported(key))?;
        if !change.applies_to(kind) {
            return Err(inapplicable(key, kind));
        }
        Ok(())
    }
}

pub(crate) type Changes = Vec<(u32, Change)>;
pub(super) fn validate_spec(spec: &super::Spec, changes: &mut Changes) -> Result<()> {
    use super::Kind;
    let kind = spec.variant().kind;
    for (_, change) in changes.iter() {
        if matches!(change, Change::LogBase(Some(_)))
            && spec.appearance().axis_min.is_some_and(|min| min <= 0.0)
        {
            return Err(invalid(
                "a logarithmic axis minimum must be greater than 0",
                "axisMin",
            ));
        }
        if kind.is_extended() || matches!(kind, Kind::Pie | Kind::Doughnut) {
            return Err(unsupported("axis"));
        }
        if matches!(kind, Kind::Scatter | Kind::Bubble) && !change.applies_to(AxisType::Value) {
            let key = if matches!(change, Change::LabelOffset(_)) {
                "labelOffset"
            } else {
                "tickLabelSkip"
            };
            return Err(
                inapplicable(key, AxisType::Value).caused_by_argument(Code::UnsupportedProperty)
            );
        }
    }
    // A secondary category axis starts hidden. Only the secondary value
    // axis receives chart-wide tick settings on creation or rebuild.
    if changes.iter().any(|(_, change)| tick(change)) {
        changes.retain(|(id, change)| {
            !tick(change) || *id == super::CATEGORY_AXIS_ID || *id == super::CATEGORY_AXIS_ID + 1
        });
        if let Some((_, secondary)) = spec.secondary_axis_ids() {
            let count = changes.len();
            for i in 0..count {
                let (id, change) = &changes[i];
                if *id == super::CATEGORY_AXIS_ID + 1 && tick(change) {
                    changes.push((secondary, change.clone()));
                }
            }
        }
    }
    // A newly authored classic chart starts with two visible plot axes.
    for id in [super::CATEGORY_AXIS_ID, super::CATEGORY_AXIS_ID + 1] {
        let visibility = changes
            .iter()
            .rev()
            .find_map(|(axis, change)| match change {
                Change::Visible(v) if *axis == id => Some(*v),
                _ => None,
            });
        if visibility == Some(false) {
            changes.retain(|(axis, change)| *axis != id || !tick(change));
        }
    }
    Ok(())
}

fn tick(change: &Change) -> bool {
    matches!(
        change,
        Change::MajorTick(_) | Change::MinorTick(_) | Change::TickLabels(_)
    )
}

fn plot_axis(axis: &Axis) -> bool {
    matches!(axis, Axis::Category(_) | Axis::Value(_))
}

pub(crate) fn chart_changes(
    changes: &mut Vec<(u32, Change)>,
    summary: Option<&Summary>,
    key: Key,
    value: Option<Scalar<'_>>,
) -> Result<()> {
    let change = parse(key, value)?;
    if changes.iter().any(|(_, existing)| {
        matches!(
            (existing, &change),
            (Change::CrossesAt(_), Change::Crosses(_)) | (Change::Crosses(_), Change::CrossesAt(_))
        )
    }) {
        return Err(invalid("choose crosses or crossesAt", key.name()));
    }
    if tick(&change)
        && let Some(summary) = summary
    {
        let chart = summary
            .chart
            .as_ref()
            .ok_or_else(|| unsupported(key.name()))?;
        let start = changes.len();
        for axis in &chart.plot_area.axes {
            if plot_axis(axis) {
                changes.push((axis.axis_id(), change.clone()));
            }
        }
        if changes.len() == start {
            return Err(unsupported(key.name()));
        }
        return Ok(());
    }
    for &role in roles(key, &change) {
        let id = if let Some(s) = summary {
            let axis = s.axis(role).ok_or_else(|| unsupported(key.name()))?;
            axis.check(key.name(), &change)?;
            axis.id
        } else {
            super::CATEGORY_AXIS_ID + u32::from(role == Role::Value)
        };
        changes.push((id, change.clone()));
    }
    Ok(())
}

pub(crate) fn error(err: litchi_drawingml::Error, changes: &[(u32, Change)]) -> Error {
    let key = if changes.iter().any(|(_, c)| matches!(c, Change::LogBase(_))) {
        "logBase"
    } else {
        "axis"
    };
    super::native(err, key)
}

/// Switching to linear must precede a nonpositive minimum. Switching to
/// logarithmic must follow a new positive minimum, regardless of input order.
pub(crate) fn apply(
    edit: &mut litchi_drawingml::chart::edit::Edit,
    ranges: &[(u32, Option<f64>, Option<f64>)],
    changes: &[(u32, Change)],
) -> litchi_drawingml::Result<()> {
    for (id, change) in changes {
        if matches!(change, Change::LogBase(None) | Change::Visible(_)) {
            edit.set_axis_property(*id, change)?;
        }
    }
    for &(id, min, max) in ranges {
        edit.set_axis_range(id, min, max)?;
    }
    for (id, change) in changes {
        if matches!(change, Change::LogBase(None) | Change::Visible(_)) {
            continue;
        }
        if tick(change)
            && edit
                .value()
                .plot_area
                .axes
                .iter()
                .any(|axis| axis.axis_id() == *id && axis.common().deleted)
        {
            continue;
        }
        edit.set_axis_property(*id, change)?;
    }
    Ok(())
}

impl ChartEdit {
    /// Reuse the resolved chart for scale and gridline changes that the
    /// authoring writer can express. Exact source equality protects unknown
    /// markup, extension payloads, custom prefixes and producer spellings.
    /// Every other case goes through the source-preserving editor.
    pub(super) fn authored_axis_edit(&self, xml: &[u8]) -> Option<Vec<u8>> {
        let chart = self.axis_source.as_deref()?;
        let primary = super::CATEGORY_AXIS_ID + 1;
        if !self.only_axis_fields()
            || self.axis_ranges.iter().any(|&(id, _, _)| id != primary)
            || self.axis_changes.iter().any(|(id, _)| *id != primary)
        {
            return None;
        }
        let external = chart
            .external_data
            .as_ref()
            .and_then(|data| data.relationship_id.as_deref());
        let mut spec = super::Spec::of(chart).ok()?;
        if spec.to_xml(external).ok()? != xml {
            return None;
        }
        let appearance = spec.appearance_mut();
        if let Some(&(_, min, max)) = self.axis_ranges.first() {
            appearance.axis_min = min;
            appearance.axis_max = max;
        }
        for (_, change) in &self.axis_changes {
            match change {
                Change::MajorUnit(n) => appearance.major_unit = Some(*n),
                Change::MajorGridlines(show) => appearance.hide_gridlines = !show,
                Change::MinorGridlines(show) => appearance.minor_gridlines = show.then_some(None),
                _ => return None,
            }
        }
        spec.to_xml(external).ok()
    }

    pub(crate) fn axis_title(&mut self, axis: &AxisSummary, title: Option<String>) -> Result<()> {
        if axis.fixed_title && title != axis.title {
            return Err(super::admission::unsupported(
                "title",
                "replace the linked or multi-run axis title in Office first",
            ));
        }
        self.axis_titles.push((axis.id, title));
        Ok(())
    }

    pub(crate) fn set_axis(
        &mut self,
        axis: &AxisSummary,
        key: &'static str,
        value: Option<Scalar<'_>>,
    ) -> Result<()> {
        match key {
            "title" => self.axis_title(
                axis,
                value
                    .map(|s| s.to_string())
                    .filter(|s| !s.eq_ignore_ascii_case("none")),
            )?,
            "min" | "max" => self.axis_bound(
                axis,
                key == "max",
                match value {
                    Some(Scalar::Number(n)) => Some(n),
                    Some(Scalar::Int(n)) => Some(n as f64),
                    _ => None,
                },
            )?,
            _ => {
                let field = match key {
                    "visible" => Key::AxisVisible,
                    "majorGridlines" => Key::MajorGridlines,
                    "minorGridlines" => Key::MinorGridlines,
                    "majorUnit" => Key::MajorUnit,
                    "minorUnit" => Key::MinorUnit,
                    "format" => Key::AxisNumFmt,
                    "logBase" => Key::LogBase,
                    "labelRotation" => Key::LabelRotation,
                    "dispUnits" => Key::DispUnits,
                    _ => return Err(unsupported(key)),
                };
                let change = parse(field, value)?;
                if axis.kind.is_none() {
                    if !(matches!(change, Change::Visible(_))
                        || axis.role == Role::Value
                            && matches!(
                                change,
                                Change::Format(_)
                                    | Change::MajorUnit(_)
                                    | Change::MinorUnit(_)
                                    | Change::MajorGridlines(_)
                                    | Change::MinorGridlines(_)
                            ))
                    {
                        return Err(super::admission::unsupported(
                            key,
                            "this setting requires a compatible value axis",
                        ));
                    }
                } else {
                    axis.check(key, &change)?;
                }
                self.axis_changes.push((axis.id, change));
            },
        }
        Ok(())
    }
}

impl Summary {
    pub(crate) fn chart_axis_value(&self, key: Key) -> Option<Value<'static>> {
        if matches!(
            key,
            Key::MajorTickMark | Key::MinorTickMark | Key::TickLabelPos
        ) {
            let mut values = self
                .chart
                .as_ref()?
                .plot_area
                .axes
                .iter()
                .filter(|a| plot_axis(a) && !a.common().deleted)
                .map(|a| match key {
                    Key::MajorTickMark => a.common().major_tick_mark.xml_value(),
                    Key::MinorTickMark => a.common().minor_tick_mark.xml_value(),
                    _ => a.common().tick_label_position.xml_value(),
                });
            let value = values.next()?;
            return values.all(|v| v == value).then(|| text_value(value));
        }
        if self.extended && key == Key::AxisFont {
            return self.axis_field(self.axis(Role::Category)?, key.name());
        }
        if matches!(key, Key::AxisFont | Key::LabelRotation) {
            let value = self.axis_field(self.axis(Role::Value)?, key.name())?;
            return (value == self.axis_field(self.axis(Role::Category)?, key.name())?)
                .then_some(value);
        }
        let role = match key {
            Key::CatAxisVisible | Key::LabelOffset | Key::TickLabelSkip => Role::Category,
            _ => Role::Value,
        };
        self.axis_field(self.axis(role)?, key.name())
    }

    #[cfg(any(feature = "xlsx", feature = "xlsb"))]
    pub(crate) fn axis_intervals(&self, id: u32) -> Option<(Option<f64>, Option<f64>)> {
        self.chart
            .as_ref()?
            .plot_area
            .axes
            .iter()
            .find_map(|axis| match axis {
                Axis::Value(a) if a.common.axis_id == id => Some((a.major_unit, a.minor_unit)),
                _ => None,
            })
    }

    pub(crate) fn axis_value(&self, axis: &AxisSummary, index: usize) -> Option<Value<'static>> {
        self.axis_field(axis, PROPS.get(index)?.name)
    }

    fn axis_field(&self, axis: &AxisSummary, key: &str) -> Option<Value<'static>> {
        match key {
            "role" => return Some(text_value(axis.role.name())),
            "title" | "axisTitle" => return axis.title.as_ref().map(text_value),
            "axisMin" | "min" => return Value::number(axis.min?),
            "axisMax" | "max" => return Value::number(axis.max?),
            _ => {},
        }
        if self.extended {
            let spec = self.spec()?;
            return match key {
                "visible" | "catAxisVisible" | "valAxisVisible" => {
                    Some(Value::Bool(!spec.extended_settings().is_some_and(|s| {
                        s.hidden[usize::from(axis.role == Role::Value)]
                    })))
                },
                "minorUnit" if axis.role == Role::Value => {
                    Value::number(spec.extended_settings()?.minor_unit()?)
                },
                "majorGridlines" if axis.role == Role::Value => {
                    Some(Value::Bool(!spec.appearance().hide_gridlines))
                },
                "minorGridlines" if axis.role == Role::Value => {
                    Some(Value::Bool(spec.appearance().minor_gridlines.is_some()))
                },
                "axisFont" => super::formatting::font_value(&spec.extended_text()?.axis),
                "axisNumFmt" | "format" if axis.role == Role::Value => {
                    Some(text_value(spec.extended_text()?.number_format.as_ref()?))
                },
                "majorUnit" if axis.role == Role::Value => {
                    Value::number(spec.appearance().major_unit?)
                },
                _ => None,
            };
        }
        let a = self
            .chart
            .as_ref()?
            .plot_area
            .axes
            .iter()
            .find(|a| a.axis_id() == axis.id)?;
        let c = a.common();
        Some(match key {
            "visible" | "catAxisVisible" | "valAxisVisible" => Value::Bool(!c.deleted),
            "majorGridlines" => Value::Bool(c.show_major_gridlines),
            "minorGridlines" => Value::Bool(c.show_minor_gridlines),
            "format" | "axisNumFmt" => text_value(&c.number_format.as_ref()?.format_code),
            "axisOrientation" => text_value(c.orientation.xml_value()),
            "crosses" if c.crosses_at.is_none() => text_value(c.cross_mode.xml_value()),
            "crossesAt" => Value::number(c.crosses_at?)?,
            "axisFont" => text_value(c.label_font()?),
            "labelRotation" => Value::number(f64::from(c.label_rotation()?) / 60_000.0)?,
            _ => match (key, a) {
                ("labelOffset", Axis::Category(a)) => Value::number(f64::from(a.label_offset?))?,
                ("labelOffset", Axis::Date(a)) => Value::number(f64::from(a.label_offset?))?,
                ("tickLabelSkip", Axis::Category(a)) => {
                    Value::number(f64::from(a.tick_label_skip?))?
                },
                ("tickLabelSkip", Axis::Series(a)) => Value::number(f64::from(a.tick_label_skip?))?,
                ("minorUnit", Axis::Value(a)) => Value::number(a.minor_unit?)?,
                ("majorUnit", Axis::Value(a)) => Value::number(a.major_unit?)?,
                ("logBase", Axis::Value(a)) => Value::number(a.log_base?)?,
                ("crossBetween", Axis::Value(a)) => text_value(a.cross_between.xml_value()),
                ("dispUnits", Axis::Value(a)) => {
                    text_value(a.display_units.as_ref()?.built_in_unit?.xml_value())
                },
                _ => return None,
            },
        })
    }
}

#[cfg(test)]
mod tests {
    use super::{Axis, AxisPosition, Code, Key, Scalar, Summary, chart_changes};
    use litchi_drawingml::chart::{Chart, DateAxis};

    #[test]
    fn date_axes_accept_label_offset_but_not_label_skip() {
        let mut chart = Chart::new();
        chart
            .plot_area
            .axes
            .push(Axis::Date(DateAxis::new(1, AxisPosition::Bottom, 2)));
        let summary = Summary::of(chart);
        let mut changes = Vec::new();
        chart_changes(
            &mut changes,
            Some(&summary),
            Key::LabelOffset,
            Some(Scalar::Int(30)),
        )
        .unwrap();
        let error = chart_changes(
            &mut changes,
            Some(&summary),
            Key::TickLabelSkip,
            Some(Scalar::Int(2)),
        )
        .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.to_string().contains("date axis"));
    }
}
