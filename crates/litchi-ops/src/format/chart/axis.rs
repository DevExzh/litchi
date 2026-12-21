//! Shared chart-axis registry, OfficeCLI shorthand and readback.
use super::{
    Axis, AxisSummary, ChartEdit, Code, Error, FormatKey, PropSpec, Result, Role, Scalar, Summary,
    ValueType, gridline, invalid, rgb, text_value,
};
use crate::node::Value;
use crate::registry::{self, Access, Entry};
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

pub(crate) fn resolve(name: &str) -> Result<Entry<usize>> {
    const ORDER: [usize; PROPS.len()] = order(PROPS);
    let i = lookup(PROPS, &ORDER, name).ok_or_else(|| {
        Error::new(Code::UnsupportedProperty, "the axis has no such property")
            .with_property_wire(name.to_owned())
    })?;
    let spec = PROPS[i];
    let mut entry = Entry::read(spec);
    if spec.access.set {
        entry.access = Access::Set(i);
    }
    entry.clear = spec.admission.clear;
    Ok(input(&entry))
}

pub(crate) const CHART: &[PropSpec] = &[
    PropSpec::new("catAxisVisible", ValueType::Bool),
    PropSpec::new("valAxisVisible", ValueType::Bool),
    super::write_only("axisVisible", ValueType::Bool),
    super::write_only("axisLine", ValueType::Text),
    super::write_only("catAxisLine", ValueType::Text),
    super::write_only("valAxisLine", ValueType::Text),
    super::write_only("axisPosition", ValueType::Text),
    PropSpec::new("majorTickMark", ValueType::Text),
    PropSpec::new("minorTickMark", ValueType::Text),
    PropSpec::new("tickLabelPos", ValueType::Text),
    PropSpec::new("crosses", ValueType::Text),
    PropSpec::new("crossesAt", ValueType::Number),
    PropSpec::new("crossBetween", ValueType::Text),
    PropSpec::new("minorUnit", ValueType::Number),
    PropSpec::new("logBase", ValueType::Number),
    PropSpec::new("axisFont", ValueType::Text),
    PropSpec::new("axisNumFmt", ValueType::Text),
    PropSpec::new("axisOrientation", ValueType::Text),
    PropSpec::new("labelRotation", ValueType::Number),
    PropSpec::new("labelOffset", ValueType::Int),
    PropSpec::new("tickLabelSkip", ValueType::Int),
    PropSpec::new("dispUnits", ValueType::Text),
];

pub(super) const fn extend<const N: usize>(
    base: [(FormatKey, PropSpec); N],
) -> [(FormatKey, PropSpec); N_FORMAT] {
    let mut all = [base[0]; N_FORMAT];
    let mut i = 0;
    while i < N {
        all[i] = base[i];
        i += 1;
    }
    while i < N_FORMAT {
        let p = CHART[i - N];
        all[i] = (FormatKey::Axis((i - N) as u8), p);
        i += 1;
    }
    all
}
pub(super) const N_FORMAT: usize = 36 + CHART.len();

/// Keep boolean switches distinct from numeric inputs until the scale is parsed.
pub(crate) fn input<S: Copy>(entry: &Entry<S>) -> Entry<S> {
    let mut entry = *entry;
    entry.spec.ty = input_type(entry.spec);
    entry
}

pub(crate) fn input_type(spec: PropSpec) -> ValueType {
    if spec.name == "logBase" {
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

fn roles(key: &str, v: &Change) -> &'static [Role] {
    match key {
        "catAxisVisible" | "catAxisLine" | "labelOffset" | "tickLabelSkip" => &[Role::Category],
        "axisPosition"
            if matches!(
                v,
                Change::Position(AxisPosition::Top | AxisPosition::Bottom)
            ) =>
        {
            &[Role::Category]
        },
        "axisVisible" | "axisLine" | "axisFont" | "labelRotation" | "majorTickMark"
        | "minorTickMark" | "tickLabelPos" => &[Role::Category, Role::Value],
        "axisPosition" if matches!(v, Change::TickLabels(_)) => &[Role::Category, Role::Value],
        _ => &[Role::Value],
    }
}

fn parse(key: &'static str, value: Option<Scalar<'_>>) -> Result<Change> {
    let bad = || invalid("invalid chart axis property", key);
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
    let token = text.trim().to_ascii_lowercase();
    let flag = matches!(v, Scalar::Bool(true));
    Ok(match key {
        "axisVisible" | "catAxisVisible" | "valAxisVisible" | "visible" => Change::Visible(flag),
        "majorGridlines" => Change::MajorGridlines(flag),
        "minorGridlines" => Change::MinorGridlines(flag),
        "majorUnit" | "minorUnit" => {
            let n = num()?;
            if n <= 0.0 {
                return Err(bad());
            }
            if key == "majorUnit" {
                Change::MajorUnit(n)
            } else {
                Change::MinorUnit(n)
            }
        },
        "logBase" => Change::LogBase(log_base(v)?),
        "axisNumFmt" | "format" if !text.is_empty() => Change::Format(text.to_owned()),
        "axisOrientation" => Change::Orientation(match token.as_str() {
            "true" | "maxmin" => AxisOrientation::MaxMin,
            "false" | "minmax" => AxisOrientation::MinMax,
            _ => return Err(bad()),
        }),
        "majorTickMark" | "minorTickMark" => {
            let tick = match token.as_str() {
                "out" | "outside" => TickMark::Out,
                "in" | "inside" => TickMark::In,
                "cross" => TickMark::Cross,
                "none" => TickMark::None,
                _ => return Err(bad()),
            };
            if key == "majorTickMark" {
                Change::MajorTick(tick)
            } else {
                Change::MinorTick(tick)
            }
        },
        "axisPosition" | "tickLabelPos" => match token.as_str() {
            "top" | "t" if key == "axisPosition" => Change::Position(AxisPosition::Top),
            "bottom" | "b" if key == "axisPosition" => Change::Position(AxisPosition::Bottom),
            "right" | "r" if key == "axisPosition" => Change::Position(AxisPosition::Right),
            "left" | "l" if key == "axisPosition" => Change::Position(AxisPosition::Left),
            "nextto" => Change::TickLabels(TickLabelPosition::NextTo),
            "high" => Change::TickLabels(TickLabelPosition::High),
            "low" => Change::TickLabels(TickLabelPosition::Low),
            "none" => Change::TickLabels(TickLabelPosition::None),
            _ => return Err(bad()),
        },
        "crosses" => Change::Crosses(match token.as_str() {
            "autozero" => AxisCrossMode::AutoZero,
            "max" => AxisCrossMode::Max,
            "min" => AxisCrossMode::Min,
            _ => return Err(bad()),
        }),
        "crossesAt" => Change::CrossesAt(num()?),
        "crossBetween" => Change::CrossBetween(match token.as_str() {
            "between" => AxisCrossBetween::Between,
            "midcat" => AxisCrossBetween::MidCategory,
            _ => return Err(bad()),
        }),
        "dispUnits" => {
            use BuiltInUnit as U;
            let unit = match token.as_str() {
                "none" => None,
                "10000" => Some(U::TenThousands),
                "100000" => Some(U::HundredThousands),
                "10000000" => Some(U::TenMillions),
                "100000000" => Some(U::HundredMillions),
                _ => Some(
                    [
                        U::Hundreds,
                        U::Thousands,
                        U::TenThousands,
                        U::HundredThousands,
                        U::Millions,
                        U::TenMillions,
                        U::HundredMillions,
                        U::Billions,
                        U::Trillions,
                    ]
                    .into_iter()
                    .find(|u| u.xml_value().eq_ignore_ascii_case(&token))
                    .ok_or_else(bad)?,
                ),
            };
            Change::DisplayUnits(unit)
        },
        "labelOffset" | "tickLabelSkip" => {
            let Scalar::Int(n) = v else { return Err(bad()) };
            let n = u32::try_from(n).map_err(|_| bad())?;
            match key {
                "labelOffset" if n <= 1000 => Change::LabelOffset(n),
                "tickLabelSkip" if n > 0 => Change::TickLabelSkip(n),
                _ => return Err(bad()),
            }
        },
        "labelRotation" => {
            let n = num()?;
            if !(-90.0..=90.0).contains(&n) {
                return Err(bad());
            }
            Change::Rotation((n * 60_000.0).round() as i32)
        },
        "axisLine" | "catAxisLine" | "valAxisLine" => Change::Line(match gridline(text, key)? {
            None => None,
            Some(Some(line)) => Some(line),
            _ => return Err(bad()),
        }),
        "axisFont"
            if !text.contains(':') && !text.trim().is_empty() && text.parse::<f64>().is_err() =>
        {
            Change::Font(None, None, Some(text.to_owned()))
        },
        "axisFont" => {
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
            let color = next().map(|s| rgb(s, key)).transpose()?;
            let name = next().map(str::to_owned);
            if fields.next().is_some() || (size.is_none() && color.is_none() && name.is_none()) {
                return Err(bad());
            }
            Change::Font(size, color, name)
        },
        _ => return Err(bad()),
    })
}

fn unsupported(key: &'static str) -> Error {
    Error::new(
        Code::UnsupportedCapability,
        "the chart has no applicable axis",
    )
    .with_property_wire(key)
}

pub(crate) type Changes = Vec<(u32, Change)>;
pub(super) fn validate_spec(spec: &super::Spec, changes: &Changes) -> Result<()> {
    use super::Kind;
    let kind = spec.variant().kind;
    for (_, change) in changes {
        if matches!(change, Change::LogBase(Some(_)))
            && spec.appearance().axis_min.is_some_and(|min| min <= 0.0)
        {
            return Err(invalid(
                "a logarithmic axis minimum must be greater than 0",
                "axisMin",
            ));
        }
        if kind.is_extended()
            || matches!(kind, Kind::Pie | Kind::Doughnut)
            || (matches!(kind, Kind::Scatter | Kind::Bubble)
                && matches!(change, Change::LabelOffset(_) | Change::TickLabelSkip(_)))
        {
            return Err(unsupported("axis"));
        }
    }
    Ok(())
}

pub(crate) fn chart_changes(
    changes: &mut Vec<(u32, Change)>,
    summary: Option<&Summary>,
    key: &'static str,
    value: Option<Scalar<'_>>,
) -> Result<()> {
    let change = parse(key, value)?;
    if changes.iter().any(|(_, existing)| {
        matches!(
            (existing, &change),
            (Change::CrossesAt(_), Change::Crosses(_)) | (Change::Crosses(_), Change::CrossesAt(_))
        )
    }) {
        return Err(invalid("choose crosses or crossesAt", key));
    }
    for &role in roles(key, &change) {
        let id = if let Some(s) = summary {
            let axis = s.axis(role).ok_or_else(|| unsupported(key))?;
            if s.extended
                || (axis.numeric
                    && matches!(change, Change::LabelOffset(_) | Change::TickLabelSkip(_)))
            {
                return Err(unsupported(key));
            }
            axis.id
        } else {
            super::CATEGORY_AXIS_ID + u32::from(role == Role::Value)
        };
        changes.push((id, change.clone()));
    }
    Ok(())
}

/// Switching to linear must precede a nonpositive minimum. Switching to
/// logarithmic must follow a new positive minimum, regardless of input order.
pub(crate) fn apply(
    edit: &mut litchi_drawingml::chart::edit::Edit,
    ranges: &[(u32, Option<f64>, Option<f64>)],
    changes: &[(u32, Change)],
) -> litchi_drawingml::Result<()> {
    for (id, change) in changes {
        if matches!(change, Change::LogBase(None)) {
            edit.set_axis_property(*id, change)?;
        }
    }
    for &(id, min, max) in ranges {
        edit.set_axis_range(id, min, max)?;
    }
    for (id, change) in changes {
        if !matches!(change, Change::LogBase(None)) {
            edit.set_axis_property(*id, change)?;
        }
    }
    Ok(())
}

impl ChartEdit {
    pub(crate) fn set_axis(
        &mut self,
        axis: &AxisSummary,
        key: &'static str,
        value: Option<Scalar<'_>>,
    ) -> Result<()> {
        match key {
            "title" => self.axis_titles.push((
                axis.id,
                value
                    .map(|s| s.to_string())
                    .filter(|s| !s.eq_ignore_ascii_case("none")),
            )),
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
                let change = parse(key, value)?;
                if !axis.numeric
                    && matches!(
                        change,
                        Change::MajorUnit(_)
                            | Change::MinorUnit(_)
                            | Change::LogBase(_)
                            | Change::DisplayUnits(_)
                    )
                {
                    return Err(unsupported(key));
                }
                self.axis_changes.push((axis.id, change));
            },
        }
        Ok(())
    }
}

impl Summary {
    pub(crate) fn chart_axis_value(&self, key: &str) -> Option<Value<'static>> {
        let role = match key {
            "catAxisVisible" | "labelOffset" | "tickLabelSkip" => Role::Category,
            _ => Role::Value,
        };
        self.axis_field(self.axis(role)?, key)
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
            "majorTickMark" => text_value(c.major_tick_mark.xml_value()),
            "minorTickMark" => text_value(c.minor_tick_mark.xml_value()),
            "tickLabelPos" => text_value(c.tick_label_position.xml_value()),
            "crosses" if c.crosses_at.is_none() => text_value(c.cross_mode.xml_value()),
            "crossesAt" => Value::number(c.crosses_at?)?,
            "axisFont" => text_value(c.label_font()?),
            "labelRotation" => Value::number(f64::from(c.label_rotation()?) / 60_000.0)?,
            _ => match (key, a) {
                ("labelOffset", Axis::Category(a)) => Value::Int(a.label_offset?.into()),
                ("labelOffset", Axis::Date(a)) => Value::Int(a.label_offset?.into()),
                ("tickLabelSkip", Axis::Category(a)) => Value::Int(a.tick_label_skip?.into()),
                ("tickLabelSkip", Axis::Series(a)) => Value::Int(a.tick_label_skip?.into()),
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
