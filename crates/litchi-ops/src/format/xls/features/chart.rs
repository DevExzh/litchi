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

pub(crate) static CHART_TABLE: Table<ChartKey, 25, 4> = Table::new(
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
    ],
    [
        alias("htitle", 7),
        alias("vtitle", 8),
        alias("chartareafill", 17),
        alias("plotareafill", 18),
    ],
);
pub(in super::super) static CHART: &[PropSpec] = &CHART_TABLE.readable();

use super::super::feature_write::native;
use super::Value;
use crate::format::biff_chart;
use crate::registry::Operation;
use crate::value::{Base, Color, ColorContext, Scalar, Scheme, Tokens};
use crate::{Code, Error, Props, Result};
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
    SIDES.get(position as usize).map(|s| super::text(s))
}

pub(super) fn blanks(mode: u8) -> Option<Value<'static>> {
    BLANKS.get(mode as usize).map(|s| super::text(s))
}

pub(super) fn fill_value(v: FrameFill) -> Value<'static> {
    match v {
        FrameFill::None => super::text("none"),
        FrameFill::Background => super::text("bg1"),
        FrameFill::Solid(c) => {
            super::owned(format!("#{:02X}{:02X}{:02X}", c.red(), c.green(), c.blue()))
        },
    }
}

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid Excel chart setting")
}

fn fill(s: &str) -> Result<FrameFill> {
    let s = s.trim();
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

fn plot(key: u8, v: Scalar<'_>) -> Result<PlotChange> {
    use PlotChange::*;
    Ok(match (key, v) {
        (0, Scalar::Text(s)) => Legend(POSITION.index(s.trim()).ok_or_else(invalid)? as u8),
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
                .position(|v| v.eq_ignore_ascii_case(s.trim()))
                .ok_or_else(invalid)? as u8,
        ),
        _ => return Err(invalid()),
    })
}

pub(in super::super) fn set(
    edit: &mut Edit,
    location: &Location,
    axis: Option<AxisKind>,
    props: &Props<'_>,
) -> Result<()> {
    let mut scale = ValueAxisChange::default();
    let mut seen = 0u32;
    for (key, value) in props.iter() {
        let name = key.as_str();
        let named = |e: Error| {
            e.with_format(litchi_core::FileFormat::Xls)
                .with_property_wire(name)
        };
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
        entry
            .prepare(Operation::Set, value, |setter, scalar| {
                if let ChartKey::Plot(k) = setter {
                    let change = plot(k, scalar.ok_or_else(invalid)?)?;
                    return edit.set_chart_plot(location, change).map_err(|e| match e {
                        Leaf::Refused(r) => Error::new(Code::UnsupportedProperty, r.reason()),
                        _ => native(e),
                    });
                }
                let title = match scalar {
                    Some(Scalar::Text(s)) => Some(s),
                    _ => None,
                };
                if let Some(property) =
                    biff_chart::setting(setter, scalar, title, axis, &mut scale)?
                {
                    edit.set_chart_property(location, property)
                        .map_err(native)?;
                }
                Ok(())
            })
            .map_err(named)?;
    }
    if scale != ValueAxisChange::default() {
        edit.set_chart_value_axis(location, scale).map_err(native)?;
    }
    Ok(())
}

#[cfg(test)]
mod tests;
