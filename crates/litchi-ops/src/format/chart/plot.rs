//! Values shared by chart creation, editing and the typed read projection.
use super::formatting::{Field, border};
use super::{Chart, Kind, Spec, TypeGroup, invalid, rgb, text_value, variant_name};
use crate::error::{Code, Error, Result};
use crate::node::Value;
use litchi_drawingml::chart::edit::formatting::{Border, PlotChange};
use litchi_drawingml::chart::{
    BarShape, DataLabels, Lines, UpDownBars, bubble, types::DisplayBlanks,
};
use litchi_drawingml::color::Rgb;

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
                None => Some(Some(border(text, key).ok_or_else(bad)?)),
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
        Code::UnsupportedProperty,
        format!("{} does not apply to a {family} chart", key.name()),
    )
    .with_property_wire(key.name())
}

pub(super) fn check_spec(field: Field, change: PlotChange, spec: &Spec) -> Result<()> {
    use Field as F;
    use Kind as K;
    let variant = spec.variant();
    let accepts = |kind| match field {
        F::DataTable if change == PlotChange::DataTable(true) => {
            matches!(kind, K::Column | K::Bar | K::Area | K::Line | K::Stock)
        },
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
        if change == PlotChange::LeaderLines(true)
            && !spec
                .appearance()
                .labels
                .is_some_and(|l| l.value || l.category || l.series || l.percent)
        {
            return Err(no_labels());
        }
        Ok(())
    } else {
        Err(unsupported(field, &variant_name(variant)))
    }
}

pub(super) fn line(style: Option<Option<Border>>) -> Value<'static> {
    let Some(Some(stroke)) = style else {
        return toggle(style.is_some());
    };
    let mut text = format!(
        "{}:{}",
        super::formatting::color_name(stroke.color).trim_start_matches('#'),
        f64::from(stroke.width) / 12700.
    );
    if let Some(dash) = stroke.dash {
        text.push(':');
        text.push_str(dash.as_str());
    }
    text_value(text)
}

fn toggle(on: bool) -> Value<'static> {
    Value::Token(if on { "true" } else { "false" })
}

fn bars(bars: &UpDownBars) -> Option<(u16, Rgb, Rgb)> {
    Some((
        u16::try_from(bars.gap_width.unwrap_or(150)).ok()?,
        bars.up_bars.as_ref()?.fill_color()?,
        bars.down_bars.as_ref()?.fill_color()?,
    ))
}

pub(super) fn value(chart: &Chart, key: Field) -> Option<Value<'static>> {
    use PlotChange as P;
    let value = match read(chart, key) {
        State::Uniform(value) => value,
        State::NoLabels => return Some(Value::Bool(false)),
        State::Unsupported | State::Mixed => return None,
    };
    Some(match value {
        P::Blanks(v) => Value::Token(v.xml_value()),
        P::VisibleOnly(v) | P::DataTable(v) | P::LeaderLines(v) | P::ShowNegative(v) => {
            Value::Bool(v)
        },
        P::SeriesLines(v) => toggle(v),
        P::DropLines(l) | P::HighLowLines(l) => line(l),
        P::UpDownBars(Some(Some((gap, up, down)))) => text_value(format!("{gap}:{up}:{down}")),
        P::UpDownBars(style) => toggle(style.is_some()),
        P::GapDepth(v) => Value::Int(i64::from(v)),
        P::Shape(v) => Value::Token(v.xml_value()),
        P::BubbleScale(v) => Value::Int(v.get().into()),
        P::Size(v) => Value::Token(if v == bubble::Size::Area {
            "area"
        } else {
            "width"
        }),
    })
}

pub(super) fn needs_change(field: Field, change: PlotChange, chart: &Chart) -> Result<bool> {
    use PlotChange as P;
    use TypeGroup as G;
    match read(chart, field) {
        _ if change == P::DataTable(true)
            && !chart.plot_area.type_groups.iter().any(|g| {
                matches!(
                    g,
                    G::Bar(_)
                        | G::Bar3D(_)
                        | G::Area(_)
                        | G::Area3D(_)
                        | G::Line(_)
                        | G::Line3D(_)
                        | G::Stock(_)
                )
            }) => {},
        State::Uniform(v) => return Ok(v != change),
        State::Mixed => return Ok(true),
        State::NoLabels if change == P::LeaderLines(false) => return Ok(false),
        State::NoLabels => return Err(no_labels()),
        State::Unsupported => {},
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

fn no_labels() -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "leader lines require visible pie or doughnut labels",
    )
    .with_property_wire(Field::LeaderLines.name())
}

enum State {
    Unsupported,
    NoLabels,
    Uniform(PlotChange),
    Mixed,
}

impl State {
    fn observe(&mut self, value: PlotChange) {
        match self {
            Self::Unsupported | Self::NoLabels => *self = Self::Uniform(value),
            Self::Uniform(old) if *old != value => *self = Self::Mixed,
            _ => {},
        }
    }
}

fn visible(labels: &DataLabels) -> bool {
    !labels.deleted
        && (labels.show_legend_key
            || labels.show_value
            || labels.show_category_name
            || labels.show_series_name
            || labels.show_percent
            || labels.show_bubble_size
            || labels.labels.iter().any(|p| {
                !p.deleted
                    && (p.text.is_some()
                        || p.show_legend_key
                        || p.show_value
                        || p.show_category_name
                        || p.show_series_name
                        || p.show_percent
                        || p.show_bubble_size)
            }))
}

// A series label collection takes precedence over the group, including deletion.
fn read(chart: &Chart, key: Field) -> State {
    use Field as F;
    use PlotChange as P;
    use TypeGroup as G;
    match key {
        F::Blanks => return State::Uniform(P::Blanks(chart.display_blanks_as)),
        F::VisibleOnly => return State::Uniform(P::VisibleOnly(chart.plot_visible_only)),
        F::DataTable => return State::Uniform(P::DataTable(chart.plot_area.data_table.is_some())),
        _ => {},
    }
    let mut result = State::Unsupported;
    for group in &chart.plot_area.type_groups {
        let value = match (key, group) {
            (F::DropLines, G::Area(g)) => P::DropLines(g.drop_lines.as_ref().map(Lines::stroke)),
            (F::DropLines, G::Area3D(g)) => P::DropLines(g.drop_lines.as_ref().map(Lines::stroke)),
            (F::DropLines, G::Line(g)) => P::DropLines(g.drop_lines.as_ref().map(Lines::stroke)),
            (F::DropLines, G::Line3D(g)) => P::DropLines(g.drop_lines.as_ref().map(Lines::stroke)),
            (F::DropLines, G::Stock(g)) => P::DropLines(g.drop_lines.as_ref().map(Lines::stroke)),
            (F::HighLowLines, G::Line(g)) => {
                P::HighLowLines(g.high_low_lines.as_ref().map(Lines::stroke))
            },
            (F::HighLowLines, G::Stock(g)) => {
                P::HighLowLines(g.high_low_lines.as_ref().map(Lines::stroke))
            },
            (F::UpDownBars, G::Line(g)) => P::UpDownBars(g.up_down_bars.as_ref().map(bars)),
            (F::UpDownBars, G::Stock(g)) => P::UpDownBars(g.up_down_bars.as_ref().map(bars)),
            (F::SeriesLines, G::Bar(g)) => P::SeriesLines(!g.series_lines.is_empty()),
            (F::SeriesLines, G::OfPie(g)) => P::SeriesLines(!g.series_lines.is_empty()),
            (F::LeaderLines, G::Pie(_) | G::Pie3D(_) | G::OfPie(_) | G::Doughnut(_)) => {
                if matches!(result, State::Unsupported) {
                    result = State::NoLabels;
                }
                let common = group.common();
                let mut inherits = common.series.is_empty();
                for ser in &common.series {
                    match &ser.data_labels {
                        None => inherits = true,
                        Some(labels) if visible(labels) => {
                            result.observe(P::LeaderLines(labels.show_leader_lines))
                        },
                        _ => {},
                    }
                }
                if inherits
                    && let Some(labels) = &common.data_labels
                    && visible(labels)
                {
                    result.observe(P::LeaderLines(labels.show_leader_lines));
                }
                continue;
            },
            (F::GapDepth, G::Bar3D(g)) => P::GapDepth(g.gap_depth.unwrap_or(150) as u16),
            (F::GapDepth, G::Line3D(g)) => P::GapDepth(g.gap_depth.unwrap_or(150) as u16),
            (F::GapDepth, G::Area3D(g)) => P::GapDepth(g.gap_depth.unwrap_or(150) as u16),
            (F::Shape, G::Bar3D(g)) => {
                for shape in g.common.series.iter().filter_map(|s| s.bar_shape) {
                    result.observe(P::Shape(shape));
                }
                P::Shape(g.shape.unwrap_or(BarShape::Box))
            },
            (F::BubbleScale, G::Bubble(g)) => P::BubbleScale(g.scale()),
            (F::ShowNegative, G::Bubble(g)) => P::ShowNegative(g.show_negative_bubbles),
            (F::Size, G::Bubble(g)) => P::Size(g.size()),
            _ => continue,
        };
        result.observe(value);
    }
    result
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::format::chart::{ChartEdit, FormatKey, Series, Summary, Variant};
    use crate::value::Scalar;
    use litchi_drawingml::line::PresetDash;

    fn fixture(kind: Kind) -> String {
        let xml = Spec::new(Variant::new(kind).with_three_d(kind == Kind::Bar))
            .with_series(Series::new("Sales", vec![1., 2.]))
            .to_xml(None)
            .unwrap();
        String::from_utf8(xml).unwrap()
    }

    fn set(xml: &str, key: Field, value: Scalar<'_>) -> Result<Option<String>> {
        let mut edit = ChartEdit::default();
        edit.format(
            &Summary::read(xml.as_bytes())?,
            FormatKey::Formatting(key),
            key.name(),
            Some(value),
        )?;
        Ok(edit
            .apply(xml.as_bytes().to_vec(), true)?
            .map(|e| String::from_utf8(e.xml).unwrap()))
    }

    fn get(xml: &str, key: Field) -> Option<String> {
        Summary::read(xml.as_bytes())
            .unwrap()
            .format(FormatKey::Formatting(key))
            .map(|v| v.to_string())
    }

    #[test]
    fn series_override_plot_settings() {
        let xml = fixture(Kind::Bar).replace("</c:val>", r#"</c:val><c:shape val="cylinder"/>"#);
        assert_eq!(get(&xml, Field::Shape), None);
        let updated = set(&xml, Field::Shape, Scalar::Text("cone"))
            .unwrap()
            .unwrap();
        assert_eq!(updated.matches(r#"<c:shape val="cone"/>"#).count(), 2);
        assert_eq!(get(&updated, Field::Shape).as_deref(), Some("cone"));
        let xml = fixture(Kind::Pie).replace(
            "</c:ser>",
            r#"<c:dLbls><c:showPercent val="1"/><c:showLeaderLines val="1"/></c:dLbls></c:ser>"#,
        );
        assert_eq!(get(&xml, Field::LeaderLines).as_deref(), Some("true"));
        assert!(
            set(&xml, Field::LeaderLines, Scalar::Bool(true))
                .unwrap()
                .is_none()
        );
        let updated = set(&xml, Field::LeaderLines, Scalar::Bool(false))
            .unwrap()
            .unwrap();
        assert_eq!(get(&updated, Field::LeaderLines).as_deref(), Some("false"));
        let both = set(&updated, Field::LeaderLines, Scalar::Bool(true))
            .unwrap()
            .unwrap();
        assert_eq!(both.matches(r#"<c:showLeaderLines val="1"/>"#).count(), 2);
    }

    #[test]
    fn missing_or_deleted_labels_stay_off() {
        let xml = fixture(Kind::Pie);
        let (start, end) = (
            xml.find("<c:dLbls>").unwrap(),
            xml.find("</c:dLbls>").unwrap() + 10,
        );
        for labels in [
            "",
            r#"<c:dLbls><c:delete val="1"/></c:dLbls>"#,
            &xml[start..end],
        ] {
            let mut source = xml.clone();
            source.replace_range(start..end, labels);
            assert!(
                set(&source, Field::LeaderLines, Scalar::Bool(false))
                    .unwrap()
                    .is_none()
            );
            let error = set(&source, Field::LeaderLines, Scalar::Bool(true)).unwrap_err();
            assert_eq!(error.property_wire(), Some("leaderlines"));
        }
    }

    #[test]
    fn modified_colors_only_report_visibility() {
        let xml = fixture(Kind::Line);
        for (field, style) in [
            (Field::DropLines, "336699:1"),
            (Field::UpDownBars, "150:336699:778899"),
        ] {
            let styled = set(&xml, field, Scalar::Text(style)).unwrap().unwrap();
            let shaped = styled.replace(r#"<c:gapWidth val="150"/>"#, "");
            assert!(set(&shaped, field, Scalar::Text(style)).unwrap().is_none());
            for modifier in ["alpha", "lumMod"] {
                let color =
                    format!(r#"<a:srgbClr val="336699"><a:{modifier} val="50000"/></a:srgbClr>"#);
                let source = shaped.replace(r#"<a:srgbClr val="336699"/>"#, &color);
                assert_eq!(get(&source, field).as_deref(), Some("true"));
                assert!(set(&source, field, Scalar::Text("true")).unwrap().is_none());
            }
        }
    }

    #[test]
    fn implicit_defaults_and_all_dash_presets_replay_exactly() {
        let xml = fixture(Kind::Bar).replace(r#"<c:dispBlanksAs val="gap"/>"#, "");
        for (key, v) in [
            (Field::Shape, Scalar::Text("box")),
            (Field::GapDepth, Scalar::Int(150)),
            (Field::Blanks, Scalar::Text("gap")),
        ] {
            assert!(set(&xml, key, v).unwrap().is_none());
        }
        let line = fixture(Kind::Line);
        for dash in PresetDash::ALL {
            let value = format!("336699:0.75:{dash}");
            let styled = set(&line, Field::DropLines, Scalar::Text(&value))
                .unwrap()
                .unwrap()
                .replace(r#" w="9525""#, "");
            assert!(styled.contains(&format!(r#"<a:prstDash val="{dash}""#)));
            assert_eq!(get(&styled, Field::DropLines), Some(value.clone()));
            assert!(
                set(&styled, Field::DropLines, Scalar::Text(&value))
                    .unwrap()
                    .is_none()
            );
        }
    }
}
