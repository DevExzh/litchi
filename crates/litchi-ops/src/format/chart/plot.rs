//! Values shared by chart creation, editing and the typed read projection.
use super::formatting::{Field, border};
use super::{Chart, Kind, Spec, TypeGroup, invalid, rgb, text_value, variant_name};
use crate::error::{Code, Error, Result};
use crate::node::Value;
use litchi_drawingml::chart::edit::formatting::PlotChange;
use litchi_drawingml::chart::{BarShape, Lines, UpDownBars, bubble, types::DisplayBlanks};

pub(super) fn parse(key: Field, text: &str, flag: bool, number: f64) -> Result<PlotChange> {
    use BarShape as B;
    use Field as F;
    use PlotChange as P;
    let bad = || invalid("invalid plot setting", key.name());
    let toggle = || match text.to_ascii_lowercase().as_str() {
        "true" | "show" | "1" => Some(true),
        "false" | "hide" | "none" | "0" => Some(false),
        _ => None,
    };
    Ok(match key {
        F::Blanks => P::Blanks(match text.to_ascii_lowercase().as_str() {
            "span" => DisplayBlanks::Span,
            "gap" => DisplayBlanks::Gap,
            "zero" => DisplayBlanks::Zero,
            _ => return Err(bad()),
        }),
        F::VisibleOnly => P::VisibleOnly(flag),
        F::DataTable => P::DataTable(flag),
        F::DropLines | F::HighLowLines => {
            let line = match toggle() {
                Some(v) => v.then_some(None),
                None => Some(Some(border(text).ok_or_else(bad)?)),
            };
            if key == F::DropLines {
                P::DropLines(line)
            } else {
                P::HighLowLines(line)
            }
        },
        F::UpDownBars => P::UpDownBars(match toggle() {
            Some(v) => v.then_some(None),
            None => {
                let (gap, colors) = text.split_once(':').ok_or_else(bad)?;
                let (up, down) = colors.split_once(':').ok_or_else(bad)?;
                let gap = gap
                    .parse::<u16>()
                    .ok()
                    .filter(|g| *g <= 500)
                    .ok_or_else(bad)?;
                Some(Some((gap, rgb(up, key.name())?, rgb(down, key.name())?)))
            },
        }),
        F::SeriesLines => P::SeriesLines(toggle().ok_or_else(bad)?),
        F::LeaderLines => P::LeaderLines(flag),
        F::GapDepth if (0.0..=500.).contains(&number) => P::GapDepth(number as u16),
        F::Shape if text.eq_ignore_ascii_case("cuboid") => P::Shape(B::Box),
        F::Shape => P::Shape(
            [
                B::Box,
                B::Cone,
                B::ConeToMax,
                B::Cylinder,
                B::Pyramid,
                B::PyramidToMax,
            ]
            .into_iter()
            .find(|v| v.xml_value().eq_ignore_ascii_case(text))
            .ok_or_else(bad)?,
        ),
        F::BubbleScale if (0.0..=300.).contains(&number) => {
            P::BubbleScale(bubble::Scale::new(number as u16).map_err(|_| bad())?)
        },
        F::ShowNegative => P::ShowNegative(flag),
        F::Size => P::Size(match text.to_ascii_lowercase().as_str() {
            "width" | "w" => bubble::Size::Width,
            "area" => bubble::Size::Area,
            _ => return Err(bad()),
        }),
        _ => return Err(bad()),
    })
}

pub(super) fn unsupported(key: Field, family: &str) -> Error {
    Error::new(
        Code::UnsupportedCapability,
        format!("{} does not apply to a {family} chart", key.name()),
    )
    .with_property_wire(key.name())
}

pub(super) fn check_spec(field: Field, spec: &Spec) -> Result<()> {
    use Field as F;
    use Kind as K;
    let variant = spec.variant();
    let accepts = |kind| match field {
        F::DropLines => matches!(kind, K::Line | K::Area | K::Stock),
        F::HighLowLines | F::UpDownBars => !variant.three_d && matches!(kind, K::Line | K::Stock),
        F::SeriesLines => !variant.three_d && matches!(kind, K::Column | K::Bar),
        F::LeaderLines => matches!(kind, K::Pie | K::Doughnut),
        F::GapDepth => variant.three_d && matches!(kind, K::Bar | K::Column | K::Line | K::Area),
        F::Shape => variant.three_d && matches!(kind, K::Column | K::Bar),
        F::BubbleScale | F::ShowNegative | F::Size => kind == K::Bubble,
        _ => !kind.is_extended(),
    };
    if accepts(variant.kind)
        || (variant.kind == K::Combo
            && (0..spec.series().len()).any(|i| accepts(spec.series_kind(i))))
    {
        Ok(())
    } else {
        Err(unsupported(field, &variant_name(variant)))
    }
}

fn line(value: Option<&Lines>) -> Value<'static> {
    let Some(stroke) = value.and_then(Lines::stroke) else {
        return toggle(value.is_some());
    };
    let mut text = format!(
        "{}:{}",
        super::formatting::color_name(stroke.color).trim_start_matches('#'),
        f64::from(stroke.width) / 12700.
    );
    if let Some(dash) = stroke.dash {
        text.push(':');
        text.push_str(match dash.as_str() {
            "sysDash" => "dash",
            "sysDot" => "dot",
            "sysDashDot" => "dashdot",
            other => other,
        });
    }
    text_value(text)
}

fn toggle(on: bool) -> Value<'static> {
    Value::Token(if on { "true" } else { "false" })
}

fn bars(value: Option<&UpDownBars>) -> Value<'static> {
    if let Some(bars) = value
        && let Some(up) = bars.up_bars.as_ref().and_then(Lines::fill_color)
        && let Some(down) = bars.down_bars.as_ref().and_then(Lines::fill_color)
    {
        return text_value(format!("{}:{up}:{down}", bars.gap_width.unwrap_or(150)));
    }
    toggle(value.is_some())
}

pub(super) fn value(chart: &Chart, key: Field) -> Option<Value<'static>> {
    use Field as F;
    match key {
        F::Blanks => return Some(Value::Token(chart.display_blanks_as.xml_value())),
        F::VisibleOnly => return Some(Value::Bool(chart.plot_visible_only)),
        F::DataTable => return Some(Value::Bool(chart.plot_area.data_table.is_some())),
        _ => {},
    }
    let mut values = chart
        .plot_area
        .type_groups
        .iter()
        .filter_map(|group| group_value(key, group));
    let first = values.next()?;
    values.all(|v| v == first).then_some(first)
}

pub(super) fn check_chart(field: Field, chart: &Chart) -> Result<()> {
    use Field as F;
    if matches!(field, F::Blanks | F::VisibleOnly | F::DataTable)
        || chart
            .plot_area
            .type_groups
            .iter()
            .any(|g| group_value(field, g).is_some())
    {
        return Ok(());
    }
    let family = super::Variant::of(chart)
        .map(variant_name)
        .unwrap_or_else(|| {
            match chart.plot_area.type_groups.first() {
                Some(TypeGroup::OfPie(_)) => "ofPie",
                Some(TypeGroup::Surface3D(_)) => "surface3d",
                _ => "surface",
            }
            .to_owned()
        });
    Err(unsupported(field, &family))
}

fn group_value(key: Field, group: &TypeGroup) -> Option<Value<'static>> {
    use Field as F;
    use TypeGroup as G;
    Some(match (key, group) {
        (F::DropLines, G::Area(g)) => line(g.drop_lines.as_ref()),
        (F::DropLines, G::Area3D(g)) => line(g.drop_lines.as_ref()),
        (F::DropLines, G::Line(g)) => line(g.drop_lines.as_ref()),
        (F::DropLines, G::Line3D(g)) => line(g.drop_lines.as_ref()),
        (F::DropLines, G::Stock(g)) => line(g.drop_lines.as_ref()),
        (F::HighLowLines, G::Line(g)) => line(g.high_low_lines.as_ref()),
        (F::HighLowLines, G::Stock(g)) => line(g.high_low_lines.as_ref()),
        (F::UpDownBars, G::Line(g)) => bars(g.up_down_bars.as_ref()),
        (F::UpDownBars, G::Stock(g)) => bars(g.up_down_bars.as_ref()),
        (F::SeriesLines, G::Bar(g)) => toggle(!g.series_lines.is_empty()),
        (F::SeriesLines, G::OfPie(g)) => toggle(!g.series_lines.is_empty()),
        (F::LeaderLines, G::Pie(_) | G::Pie3D(_) | G::OfPie(_) | G::Doughnut(_)) => Value::Bool(
            group
                .common()
                .data_labels
                .as_ref()
                .is_some_and(|l| l.show_leader_lines),
        ),
        (F::GapDepth, G::Bar3D(g)) => Value::Int(g.gap_depth.unwrap_or(150).into()),
        (F::GapDepth, G::Line3D(g)) => Value::Int(g.gap_depth.unwrap_or(150).into()),
        (F::GapDepth, G::Area3D(g)) => Value::Int(g.gap_depth.unwrap_or(150).into()),
        (F::Shape, G::Bar3D(g)) => Value::Token(g.shape.unwrap_or(BarShape::Box).xml_value()),
        (F::BubbleScale, G::Bubble(g)) => Value::Int(g.scale().get().into()),
        (F::ShowNegative, G::Bubble(g)) => Value::Bool(g.show_negative_bubbles),
        (F::Size, G::Bubble(g)) => Value::Token(if g.size() == bubble::Size::Area {
            "area"
        } else {
            "width"
        }),
        _ => return None,
    })
}
