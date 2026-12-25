//! Chart keys that set a property of one or all series.
use super::{ChartKey, Entry, PropSpec, fail, invalid, named, parts, trim};
use crate::format::biff_chart::SeriesKey;
use crate::format::xls::series::{self, Rows};
use crate::node::Value;
use crate::registry::{Access, Constraint};
use crate::value::{Scalar, Tokens, ValueType};
use crate::{Code, PropValue, Props, Result};
use litchi_xls::sheet_features::edit::Edit;

const ROWS: [(SeriesKey, &str, ValueType); 10] = [
    (SeriesKey::LineWidth, "lineWidth", ValueType::Number),
    (SeriesKey::LineDash, "lineDash", ValueType::Text),
    (SeriesKey::Marker, "marker", ValueType::Text),
    (SeriesKey::MarkerSize, "markerSize", ValueType::Int),
    (SeriesKey::MarkerColor, "markerColor", ValueType::Text),
    (SeriesKey::ShowMarker, "showMarker", ValueType::Bool),
    (SeriesKey::Smooth, "smooth", ValueType::Bool),
    (SeriesKey::InvertIfNegative, "invertIfNeg", ValueType::Bool),
    (SeriesKey::Colors, "colors", ValueType::Text),
    (SeriesKey::Categories, "categories", ValueType::Text),
];
pub(super) const COUNT: usize = ROWS.len();

/// The values are read from the series nodes, which load them on demand.
pub(super) const fn entry(i: usize) -> Entry<ChartKey> {
    let (key, name, ty) = ROWS[i];
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    Entry {
        spec,
        access: Access::Set(ChartKey::Series(key)),
        constraint: Constraint::None,
        clear: false,
    }
}

#[inline(never)]
fn owned(value: Scalar<'_>) -> PropValue<'static> {
    match value {
        Scalar::Int(n) => PropValue::Int(n),
        Scalar::Number(n) => n.into(),
        Scalar::Bool(on) => PropValue::Bool(on),
        Scalar::Text(s) | Scalar::Token(s) => s.to_owned().into(),
        _ => PropValue::Null,
    }
}

struct Assignment<'a> {
    series: u32,
    property: &'static str,
    name: &'a str,
    value: PropValue<'static>,
}

/// Series assignments of one `set`, checked for conflicts before any edit.
#[derive(Default)]
pub(super) struct Assignments<'a>(Vec<Assignment<'a>>);

/// The number and field of a `series{N}.field` key.
#[inline(never)]
fn dotted(name: &str) -> Option<(u32, &'static str)> {
    static FIELDS: Tokens = Tokens::new("series", &["name", "values", "color"], &[]);
    let (series, field) = name.split_once('.')?;
    let (prefix, digits) = series.split_at_checked(6)?;
    let field = FIELDS.values().get(FIELDS.index(field)?)?;
    let number = digits.parse().ok().filter(|n| (1..=20).contains(n))?;
    (prefix.eq_ignore_ascii_case("series") && !digits.starts_with(['0', '+']))
        .then_some((number, field))
}

impl<'a> Assignments<'a> {
    #[inline(never)]
    fn push(
        &mut self,
        series: u32,
        property: &'static str,
        name: &'a str,
        value: PropValue<'static>,
    ) -> Result<()> {
        let old = self
            .0
            .iter()
            .find(|a| a.series == series && a.property == property);
        match old {
            Some(old) if old.value == value => Ok(()),
            Some(_) => Err(fail(
                Code::UnsupportedProperty,
                "conflicting values for the same series property",
            )),
            None => {
                self.0.push(Assignment {
                    series,
                    property,
                    name,
                    value,
                });
                Ok(())
            },
        }
    }

    /// Take a `series{N}` key; other keys belong to the chart.
    #[inline(never)]
    pub(super) fn dotted(
        &mut self,
        rows: Option<&Rows>,
        name: &'a str,
        value: &PropValue<'_>,
    ) -> Result<bool> {
        let Some((number, property)) = dotted(name) else {
            return Ok(false);
        };
        let series = rows
            .and_then(|rows| rows.plotted().nth(number as usize - 1))
            .ok_or_else(|| fail(Code::OutOfRange, "the chart has no series with this number"))?;
        let entry = Entry::<()> {
            spec: PropSpec::new(property, ValueType::Text),
            access: Access::Set(()),
            constraint: Constraint::None,
            clear: false,
        };
        let value = entry.prepare(crate::registry::Operation::Set, value, |(), v| {
            v.map(owned).ok_or_else(invalid)
        })?;
        self.push(series, property, name, value)?;
        Ok(true)
    }

    /// Expand a chart key over the series that can store it.
    #[inline(never)]
    pub(super) fn chart(
        &mut self,
        rows: Option<&Rows>,
        key: SeriesKey,
        name: &'a str,
        value: Scalar<'_>,
    ) -> Result<()> {
        let missing = || {
            fail(
                Code::UnsupportedProperty,
                "the chart has no series with this property",
            )
        };
        let rows = rows.ok_or_else(missing)?;
        let text = match value {
            Scalar::Text(s) | Scalar::Token(s) => trim(s),
            _ => "",
        };
        // Marker, smooth and inverted fill depend on the chart type.
        let (property, needs) = match key {
            SeriesKey::LineWidth => ("lineWidth", None),
            SeriesKey::LineDash => ("lineDash", None),
            SeriesKey::Categories => ("categories", None),
            SeriesKey::Colors => ("color", None),
            SeriesKey::Smooth => ("smooth", Some("smooth")),
            SeriesKey::InvertIfNegative => ("invertIfNeg", Some("invertIfNeg")),
            SeriesKey::MarkerSize => ("markerSize", Some("marker")),
            SeriesKey::MarkerColor => ("markerColor", Some("marker")),
            SeriesKey::Marker | SeriesKey::ShowMarker => ("marker", Some("marker")),
        };
        let mut targets = Vec::new();
        let mut hidden = false;
        let column = series::PROPS.iter().position(|p| Some(p.name) == needs);
        for series in rows.plotted() {
            let current = column.and_then(|i| rows.value(series, i));
            if needs.is_none() || current.is_some() {
                targets.push(series);
            }
            hidden |= current.and_then(Value::as_str) == Some("none");
        }
        if targets.is_empty() {
            return Err(missing());
        }
        if key == SeriesKey::Colors && targets.len() == 1 && text.contains(',') {
            return Err(fail(
                Code::UnsupportedProperty,
                "use one color for each series of an XLS chart",
            ));
        }
        let shown = value == Scalar::Bool(true);
        if key == SeriesKey::ShowMarker && shown {
            return if hidden {
                Err(fail(
                    Code::UnsupportedProperty,
                    "choose a marker symbol, such as marker=circle, for an XLS chart series",
                ))
            } else {
                Ok(())
            };
        }
        // Each color belongs to one series. Other values apply to all.
        let values: Vec<(&'static str, Scalar<'_>)> = match key {
            SeriesKey::Colors => {
                let colors = parts(text, ',').into_iter();
                colors.map(|v| (property, Scalar::Text(v))).collect()
            },
            SeriesKey::Marker => match *parts(text, ':').as_slice() {
                [symbol, ref rest @ ..] if rest.len() < 3 => {
                    let mut values = vec![(property, Scalar::Text(symbol))];
                    if let Some(size) = rest.first() {
                        let size = size.parse().map_err(|_| invalid())?;
                        values.push(("markerSize", Scalar::Int(size)));
                    }
                    if let Some(&color) = rest.get(1) {
                        values.push(("markerColor", Scalar::Text(color)));
                    }
                    values
                },
                _ => return Err(invalid()),
            },
            SeriesKey::ShowMarker => vec![(property, Scalar::Text("none"))],
            _ => vec![(property, value)],
        };
        for (i, series) in targets.into_iter().enumerate() {
            for (n, &(property, value)) in values.iter().enumerate() {
                if key != SeriesKey::Colors || i == n {
                    self.push(series, property, name, owned(value))?;
                }
            }
        }
        Ok(())
    }

    #[inline(never)]
    pub(super) fn apply(self, edit: &mut Edit, rows: Option<&Rows>) -> Result<()> {
        let Some(rows) = rows else { return Ok(()) };
        for a in self.0 {
            let name = a.name;
            let props = Props::new().with(crate::Key::wire(a.property), a.value);
            series::set(edit, rows, a.series, &props).map_err(|error| named(error, name))?;
        }
        Ok(())
    }
}
