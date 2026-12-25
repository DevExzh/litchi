//! Property tables for existing Excel charts and their axes.

use super::{
    Access, BOOL, ChartKey, Entry, INT, NUMBER, PropSpec, TEXT, Table, alias, entry, read,
};

mod axis;
mod line;
mod series;
pub(super) use axis::{axis_values, chart_values};

const AXIS_CORE: usize = 12;
const AXIS_COUNT: usize = AXIS_CORE + axis::AXIS.len();
const CHART_CORE: usize = 26;
const CHART_AXES: usize = CHART_CORE + axis::CHART.len();
const CHART_COUNT: usize = CHART_AXES + series::COUNT;

/// The shared keys followed by the axis settings.
const fn extend<const N: usize>(
    core: &[Entry<ChartKey>],
    rows: &[(AxisKey, &'static str, super::ValueType, bool)],
) -> [Entry<ChartKey>; N] {
    let mut entries = [core[0]; N];
    let mut i = 0;
    while i < N {
        entries[i] = if i >= CHART_AXES {
            series::entry(i - CHART_AXES)
        } else if i < core.len() {
            core[i]
        } else {
            axis::row(&rows[i - core.len()])
        };
        i += 1;
    }
    entries
}

pub(crate) static AXIS_TABLE: Table<ChartKey, AXIS_COUNT, 0> = Table::new(
    extend(
        &[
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
        &axis::AXIS,
    ),
    [],
);
pub(in super::super) static AXIS: &[PropSpec] = &AXIS_TABLE.readable();

pub(crate) static CHART_TABLE: Table<ChartKey, CHART_COUNT, 11> = Table::new(
    extend(
        &[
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
            entry(read("legend", TEXT), Access::Set(ChartKey::Plot(0))),
            entry(read("legend.overlay", BOOL), Access::Set(ChartKey::Plot(1))),
            entry(read("chartFill", TEXT), Access::Set(ChartKey::Plot(2))),
            entry(read("plotFill", TEXT), Access::Set(ChartKey::Plot(3))),
            entry(read("gapdepth", INT), Access::Set(ChartKey::Plot(4))),
            entry(read("firstSliceAngle", INT), Access::Set(ChartKey::Plot(5))),
            entry(read("explosion", INT), Access::Set(ChartKey::Plot(6))),
            entry(read("holeSize", INT), Access::Set(ChartKey::Plot(7))),
            entry(read("bubbleScale", INT), Access::Set(ChartKey::Plot(8))),
            entry(read("dispBlanksAs", TEXT), Access::Set(ChartKey::Plot(9))),
            entry(read("plotvisonly", BOOL), Access::Set(ChartKey::Plot(10))),
        ],
        &axis::CHART,
    ),
    [
        alias("htitle", 7),
        alias("vtitle", 8),
        alias("chartareafill", 17),
        alias("plotareafill", 18),
        alias("plotvisibleonly", 25),
        alias("chartarea.border", CHART_AXES - 2),
        alias("plotarea.border", CHART_AXES - 1),
        alias("dash", CHART_AXES + 1),
        alias("marker.color", CHART_AXES + 4),
        alias("showMarkers", CHART_AXES + 5),
        alias("invertifnegative", CHART_AXES + 7),
    ],
);
pub(in super::super) static CHART: &[PropSpec] = &CHART_TABLE.readable();

use super::super::feature_write::native;
use super::super::series::Rows;
use super::{Value, text};
use crate::format::biff_chart::{self, AxisKey};
use crate::registry::Operation;
use crate::value::{Base, Color, ColorContext, Scalar, Scheme, Tokens};
use crate::{Code, Error, Props, Result};
use litchi_core::edit::RefusalKind;
use litchi_xls::chart::{AxisKind, FrameFill, Location, PlotChange, ValueAxisChange};
use litchi_xls::sheet_features::edit::{Edit, Error as Leaf};

static SIDES: &[&str] = &["bottom", "topRight", "top", "right", "left", "none"];
static POSITION: Tokens = Tokens::new(
    "legend",
    SIDES,
    &[
        ("b", 0),
        ("false", 5),
        ("hidden", 5),
        ("hide", 5),
        ("l", 4),
        ("off", 5),
        ("r", 3),
        ("show", 0),
        ("t", 2),
        ("tr", 1),
        ("true", 0),
    ],
);
static BLANKS: &[&str] = &["gap", "zero", "span"];

pub(super) fn legend(position: u8) -> Option<Value<'static>> {
    SIDES.get(position as usize).map(|s| text(s))
}

pub(super) fn blanks(mode: u8) -> Option<Value<'static>> {
    BLANKS.get(mode as usize).map(|s| text(s))
}

pub(super) fn fill_value(v: FrameFill) -> Value<'static> {
    match v {
        FrameFill::None => text("none"),
        FrameFill::Background => text("bg1"),
        FrameFill::Solid(c) => {
            super::owned(format!("#{:02X}{:02X}{:02X}", c.red(), c.green(), c.blue()))
        },
    }
}

#[cold]
#[inline(never)]
fn fail(code: Code, reason: &'static str) -> Error {
    Error::new(code, reason)
}

#[cold]
#[inline(never)]
fn invalid() -> Error {
    fail(Code::InvalidValue, "invalid Excel chart setting")
}

#[cold]
#[inline(never)]
fn refused(error: Leaf) -> Error {
    match error {
        Leaf::Refused(r) if r.kind() != RefusalKind::InvalidValue => {
            fail(Code::UnsupportedProperty, r.reason())
        },
        _ => native(error),
    }
}

#[inline(never)]
fn fill(s: &str) -> Result<FrameFill> {
    let s = trim(s);
    if s.eq_ignore_ascii_case("none") {
        return Ok(FrameFill::None);
    }
    let unsupported = |reason| Error::new(Code::UnsupportedProperty, reason);
    if let Ok(c) = Color::parse(s, ColorContext::Drawing) {
        if let Base::Scheme(scheme) = c.base() {
            if scheme == Scheme::Background1 && c.transforms().is_empty() {
                return Ok(FrameFill::Background);
            }
            return Err(unsupported(
                "bg1 is the only theme color available for an XLS chart frame",
            ));
        }
        return super::super::style::rgb(Some(Scalar::Color(c)))
            .map(FrameFill::Solid)
            .ok_or_else(|| unsupported("use an opaque RGB color for an XLS chart frame"));
    }
    let stops = s
        .rsplit_once(':')
        .filter(|(_, n)| n.parse::<i32>().is_ok())
        .map_or(s, |(stops, _)| stops);
    if stops.contains('-')
        && stops
            .split('-')
            .all(|v| Color::parse(v.trim(), ColorContext::Drawing).is_ok())
    {
        return Err(unsupported(
            "use a solid color instead of a gradient for an XLS chart frame",
        ));
    }
    Err(invalid())
}

#[inline(never)]
fn plot(key: u8, v: Scalar<'_>) -> Result<PlotChange> {
    use PlotChange::*;
    Ok(match (key, v) {
        (0, Scalar::Text(s)) => Legend(POSITION.index(trim(s)).ok_or_else(invalid)? as u8),
        (1, Scalar::Bool(on)) => LegendOverlay(on),
        (2, Scalar::Text(s)) => ChartFill(fill(s)?),
        (3, Scalar::Text(s)) => PlotFill(fill(s)?),
        (4, Scalar::Int(n @ 0..=500)) => GapDepth(n as u16),
        (5, Scalar::Int(n @ 0..=360)) => FirstSliceAngle(n as u16),
        (6, Scalar::Int(n @ 0..=400)) => Explosion(n as u16),
        (7, Scalar::Int(n @ 1..=90)) => HoleSize(n as u16),
        (8, Scalar::Int(n @ 0..=300)) => BubbleScale(n as u16),
        (9, Scalar::Text(s)) => Blanks(
            BLANKS
                .iter()
                .position(|v| v.eq_ignore_ascii_case(trim(s)))
                .ok_or_else(invalid)? as u8,
        ),
        (10, Scalar::Bool(on)) => VisibleOnly(on),
        _ => return Err(invalid()),
    })
}

/// An assignment that needs the state of the axes.
struct Pending<'a> {
    key: ChartKey,
    name: &'a str,
    value: Value<'static>,
}

impl Pending<'_> {
    /// Visibility decides which axes take ticks. A linear scale comes before
    /// new bounds, and a logarithmic one after them.
    fn stage(&self) -> u8 {
        match self.key {
            ChartKey::Axis(AxisKey::Visible | AxisKey::CatVisible | AxisKey::ValVisible) => 0,
            ChartKey::Axis(AxisKey::LogBase)
                if axis::log_base(self.value.as_scalar()).is_ok_and(|on| !on) =>
            {
                0
            },
            ChartKey::Axis(AxisKey::LogBase) => 1,
            _ => 2,
        }
    }
}

/// Apply the assignments of one stage.
#[inline(never)]
fn flush(
    target: &mut Target<'_>,
    pending: &[Pending<'_>],
    stage: u8,
    selected: Option<usize>,
) -> Result<()> {
    for item in pending.iter().filter(|p| p.stage() == stage) {
        axis::apply(target, item.key, item.value.as_scalar(), selected)
            .map_err(|error| named(error, item.name))?;
    }
    Ok(())
}

/// The trimmed parts of a value.
#[inline(never)]
fn parts(text: &str, separator: char) -> Vec<&str> {
    text.split(separator).map(trim).collect()
}

#[inline(never)]
fn trim(text: &str) -> &str {
    text.trim()
}

/// The chart that a `set` changes.
struct Target<'a> {
    edit: &'a mut Edit,
    location: &'a Location,
}

impl Target<'_> {
    #[inline(never)]
    fn plot(&mut self, change: PlotChange) -> Result<()> {
        self.edit
            .set_chart_plot(self.location, change)
            .map_err(refused)
    }
}

#[cold]
#[inline(never)]
fn named(error: Error, name: &str) -> Error {
    error
        .with_format(litchi_core::FileFormat::Xls)
        .with_property_wire(name)
}

pub(in super::super) fn set(
    edit: &mut Edit,
    location: &Location,
    axis: Option<(AxisKind, usize)>,
    rows: Option<&Rows>,
    props: &Props<'_>,
) -> Result<()> {
    let mut target = Target { edit, location };
    let mut scale = ValueAxisChange::default();
    // The callers' names of the bounds and intervals.
    let mut names = [None; 4];
    let mut seen = 0u128;
    let mut pending = Vec::new();
    let mut crossing = false;
    let mut series = series::Assignments::default();
    for (key, value) in props.iter() {
        let name = key.as_str();
        let named = |error| named(error, name);
        if axis.is_none() && series.dotted(rows, name, value).map_err(named)? {
            continue;
        }
        let (index, entry) = if axis.is_some() {
            AXIS_TABLE.resolve(name)
        } else {
            CHART_TABLE.resolve(name)
        }
        .map_err(named)?;
        if seen & (1 << index) != 0 {
            return Err(named(Error::new(
                Code::InvalidArgument,
                "a chart property was assigned more than once",
            )));
        }
        seen |= 1 << index;
        let mut entry = *entry;
        if matches!(entry.access, Access::Set(ChartKey::Axis(AxisKey::LogBase))) {
            entry.spec.ty = super::SCALAR;
        }
        entry
            .prepare(Operation::Set, value, |setter, scalar| {
                match setter {
                    ChartKey::Plot(k) => {
                        let change = plot(k, scalar.ok_or_else(invalid)?)?;
                        return target.plot(change);
                    },
                    ChartKey::Series(key) => {
                        return series.chart(rows, key, name, scalar.ok_or_else(invalid)?);
                    },
                    ChartKey::Axis(_) | ChartKey::Gridlines | ChartKey::MinorGridlines => {
                        if matches!(
                            setter,
                            ChartKey::Axis(AxisKey::Crosses | AxisKey::CrossesAt)
                        ) && std::mem::replace(&mut crossing, true)
                        {
                            return Err(fail(Code::InvalidValue, "choose crosses or crossesAt"));
                        }
                        pending.push(Pending {
                            key: setter,
                            name,
                            value: Value::from(scalar.ok_or_else(invalid)?).into_owned(),
                        });
                        return Ok(());
                    },
                    _ => (),
                }
                let title = match scalar {
                    Some(Scalar::Text(s)) => Some(s),
                    _ => None,
                };
                if let Some(property) =
                    biff_chart::setting(setter, scalar, title, axis.map(|a| a.0), &mut scale)?
                {
                    let edit = &mut *target.edit;
                    edit.set_chart_property(location, property)
                        .map_err(native)?;
                } else {
                    let i = match setter {
                        ChartKey::Minimum => 0,
                        ChartKey::Maximum => 1,
                        ChartKey::Major => 2,
                        _ => 3,
                    };
                    names[i] = Some(name);
                }
                Ok(())
            })
            .map_err(named)?;
    }
    let selected = axis.map(|a| a.1);
    flush(&mut target, &pending, 0, selected)?;
    if scale != ValueAxisChange::default() {
        let edit = &mut *target.edit;
        if let Err(error) = edit.set_chart_value_axis(location, scale) {
            // Name the lower bound only when it is refused on its own.
            let alone = ValueAxisChange {
                minimum: scale.minimum,
                ..ValueAxisChange::default()
            };
            let [first, rest @ ..] = names;
            let rest = rest.into_iter().flatten().next();
            let first = first
                .filter(|_| rest.is_none() || edit.set_chart_value_axis(location, alone).is_err());
            let name = first.or(rest).unwrap_or_default();
            return Err(named(refused(error), name));
        }
    }
    flush(&mut target, &pending, 1, selected)?;
    flush(&mut target, &pending, 2, selected)?;
    series.apply(target.edit, rows)
}

#[cfg(test)]
mod tests;
