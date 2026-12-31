//! Numbered overrides on ordinary charts. Each group of four rows addresses
//! one point of the first series. The remaining rows select a whole series.
use super::{
    Argb, FormatKey, Kind, MarkerStyle, PropSpec, Result, Scalar, SeriesFormat as F, Spec, Summary,
    TypeGroup, ValueType, admission, argb, invalid, marker, text_value,
};
use crate::node::Value;

macro_rules! names {
    ($($n:literal),*) => {
        [$(concat!("point", $n, ".color"), concat!("point", $n, ".line"),
           concat!("point", $n, ".explosion"), concat!("point", $n, ".marker"),)*
           "series1.marker", "series2.marker", "series3.marker"]
    }
}
static NAMES: [&str; 27] = names!(1, 2, 3, 4, 5, 6);
pub(super) const COUNT: usize = NAMES.len();
pub(super) const SERIES: u8 = 24;

pub(super) const fn row(i: usize) -> (FormatKey, PropSpec) {
    let ty = if i < SERIES as usize && i % 4 == 2 {
        ValueType::Int
    } else {
        ValueType::Text
    };
    (FormatKey::Detail(i as u8), PropSpec::new(NAMES[i], ty))
}

pub(super) fn fill(key: FormatKey) -> bool {
    matches!(key, FormatKey::Detail(i) if i < SERIES && i % 4 == 0)
}

fn position(i: u8) -> usize {
    usize::from(i.saturating_sub(SERIES))
}

fn parse(i: u8, value: Option<Scalar<'_>>, id: u32) -> Result<F> {
    let name = NAMES[usize::from(i)];
    let text = match value {
        Some(Scalar::Text(s) | Scalar::Token(s)) => s.trim(),
        _ => "",
    };
    let point = u32::from(i / 4);
    let symbol = || marker(text).map_err(|e| e.with_property_wire(name));
    Ok(match i {
        SERIES.. => F::SeriesMarker(id, symbol()?),
        _ if i % 4 == 0 => F::PointColor(point, argb(text, name)?),
        _ if i % 4 == 1 => F::PointLine(point, argb(text, name)?),
        _ if i % 4 == 2 => match value {
            Some(Scalar::Int(n @ 0..=400)) => F::PointExplosion(point, n as u32),
            _ => {
                return Err(invalid(
                    "a slice offset is a percentage from 0 through 400",
                    name,
                ));
            },
        },
        _ => F::PointMarker(point, symbol()?),
    })
}

pub(super) fn add(i: u8, value: Option<Scalar<'_>>) -> Result<F> {
    parse(i, value, u32::from(i.saturating_sub(SERIES)))
}

pub(super) fn supports(spec: &Spec, i: u8) -> Result<bool> {
    let pos = position(i);
    let Some(series) = spec.series().get(pos) else {
        return Ok(false);
    };
    if i < SERIES && usize::from(i / 4) >= series.values.len() {
        return Err(admission::unsupported(
            NAMES[usize::from(i)],
            "the first series has no value at this position",
        ));
    }
    let variant = spec.variant();
    let kind = if variant.kind == Kind::Combo {
        spec.series_kind(pos)
    } else {
        variant.kind
    };
    let markers = !variant.three_d && matches!(kind, Kind::Line | Kind::Scatter | Kind::Radar);
    let slices = matches!(kind, Kind::Pie | Kind::Doughnut);
    Ok(match i {
        SERIES.. => markers,
        _ if i % 4 == 3 => markers,
        _ if i % 4 == 2 => slices,
        _ => {
            markers
                || slices
                || matches!(kind, Kind::Column | Kind::Bar | Kind::Bubble)
                || (kind == Kind::Area && !variant.three_d)
        },
    })
}

#[cfg(any(feature = "xlsx", feature = "xlsb"))]
impl super::AddProps {
    // Check the original cells before blank cache entries become layout zeros.
    pub(crate) fn check_points(&self, values: &[String]) -> Result<()> {
        for &key in &self.requested {
            if let FormatKey::Detail(i) = key
                && i < SERIES
                && values.get(usize::from(i / 4)).is_some_and(String::is_empty)
            {
                return Err(admission::unsupported(
                    NAMES[usize::from(i)],
                    "the selected point is blank",
                ));
            }
        }
        Ok(())
    }
}

impl super::ChartEdit {
    pub(super) fn apply_points(
        &self,
        edit: &mut litchi_drawingml::chart::Edit,
        clearing: bool,
    ) -> Result<()> {
        for &(index, key, change) in &self.formats {
            if change.is_point() && matches!(change, F::ClearColorRule(..)) == clearing {
                edit.format_series(index, change).map_err(|e| {
                    let error = super::native(e, key);
                    if error.code() == crate::Code::InvalidValue {
                        error.caused_by_argument(crate::Code::UnsupportedProperty)
                    } else {
                        error
                    }
                })?;
            }
        }
        Ok(())
    }

    pub(super) fn detail(
        &mut self,
        summary: &Summary,
        i: u8,
        value: Option<Scalar<'_>>,
    ) -> Result<()> {
        let name = NAMES[usize::from(i)];
        let source = summary.series.get(position(i));
        let id = source.map_or(0, |s| s.index);
        let change = parse(i, value, id)?;
        if self.requested.contains(&FormatKey::Detail(i)) {
            return Err(super::Assigned::duplicate(name, name));
        }
        if source.is_none() || summary.extended {
            return Err(admission::unsupported(
                name,
                "this chart has no such ordinary series",
            ));
        }
        self.requested.push(FormatKey::Detail(i));
        self.formats
            .push(((i < SERIES).then_some(id), name, change));
        Ok(())
    }
}

pub(super) fn value(summary: &Summary, i: u8) -> Option<Value<'static>> {
    let chart = summary.chart.as_ref()?;
    let first = summary.series.get(position(i))?.index;
    let (group, series) = chart.plot_area.type_groups.iter().find_map(|g| {
        g.common()
            .series
            .iter()
            .find(|s| s.index == first)
            .map(|s| (g, s))
    })?;
    let marker = matches!(
        group,
        TypeGroup::Line(_) | TypeGroup::Scatter(_) | TypeGroup::Radar(_)
    );
    if i >= SERIES {
        let symbol = series.marker_symbol?;
        return (marker && symbol != MarkerStyle::Picture).then(|| text_value(symbol.xml_value()));
    }
    let index = u32::from(i / 4);
    let point = series.data_points.iter().find(|p| p.index == index)?;
    match i % 4 {
        2 if matches!(
            group,
            TypeGroup::Pie(_) | TypeGroup::Pie3D(_) | TypeGroup::Doughnut(_)
        ) =>
        {
            Some(Value::Int(i64::from(
                point.explosion.filter(|&v| v <= 400)?,
            )))
        },
        3 if marker && point.marker_symbol != Some(MarkerStyle::Picture) => {
            Some(text_value(point.marker_symbol?.xml_value()))
        },
        field @ (0 | 1)
            if marker
                || matches!(
                    group,
                    TypeGroup::Pie(_)
                        | TypeGroup::Pie3D(_)
                        | TypeGroup::Doughnut(_)
                        | TypeGroup::Bar(_)
                        | TypeGroup::Bar3D(_)
                        | TypeGroup::Bubble(_)
                        | TypeGroup::Area(_)
                ) =>
        {
            let shape = if marker {
                point.marker_shape_properties.as_ref()
            } else {
                point.shape_properties.as_ref()
            }?;
            Some(text_value(color(shape.as_xml(), field == 1)?.to_string()))
        },
        _ => None,
    }
}

pub(super) fn color(xml: &[u8], line: bool) -> Option<Argb> {
    use crate::format::chart_attr::get;
    let (fill, alpha) = if line {
        ("ln solidFill srgbClr", "ln solidFill srgbClr alpha")
    } else {
        ("solidFill srgbClr", "solidFill srgbClr alpha")
    };
    let rgb = super::Rgb::parse(&get(xml, fill, b"val")?).ok()?;
    Some(match get(xml, alpha, b"val") {
        Some(v) => {
            let n = v.parse::<u32>().ok().filter(|&n| n <= 100_000)?;
            Argb::with_alpha(rgb, ((n * 255 + 50_000) / 100_000) as u8)
        },
        None => Argb::opaque(rgb),
    })
}

#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "docx", feature = "pptx"))]
impl Summary {
    // A size supplied by an individual series symbol must not create
    // markers on the other series.
    pub(crate) fn automatic_size(&self) -> bool {
        self.series.len() <= 3
            && self.chart.as_ref().is_some_and(|chart| {
                chart
                    .plot_area
                    .type_groups
                    .iter()
                    .flat_map(|g| &g.common().series)
                    .all(|s| {
                        matches!(
                            (s.marker_symbol, s.marker_size),
                            (None, None) | (Some(_), Some(9))
                        )
                    })
            })
    }

    // The summary's palette can include an outline or a gradient stop.
    // Restore those from their own keys before applying point overrides.
    // Return true when treating the projected color as a fill would change it.
    pub(crate) fn dump_point_style(&self, props: &mut crate::Props<'static>) -> bool {
        use super::formatting::Field;
        use crate::Key;
        use crate::format::chart_attr::get;
        let Some(group) = self
            .chart
            .as_ref()
            .and_then(|c| c.plot_area.type_groups.first())
        else {
            return false;
        };
        if matches!(
            group,
            TypeGroup::Line(_) | TypeGroup::Radar(_) | TypeGroup::Scatter(_)
        ) {
            return false;
        }
        let Some(shape) = group
            .common()
            .series
            .first()
            .and_then(|s| s.shape_properties.as_ref())
        else {
            return false;
        };
        let xml = shape.as_xml();
        if let Some(line) = get(xml, "ln solidFill srgbClr", b"val") {
            let mut outline = line;
            if let Some(width) = self.series_value(0, "lineWidth") {
                outline.push(':');
                outline.push_str(&width.to_string());
                if let Some(dash) = self.series_value(0, "lineDash") {
                    outline.push(':');
                    outline.push_str(&dash.to_string());
                }
            }
            props.push(Key::wire("seriesOutline"), outline);
        }
        if let Some(gradient) = self.format(FormatKey::Formatting(Field::Gradient)) {
            props.push(Key::wire("gradient"), gradient.to_string());
        }
        get(xml, "solidFill srgbClr", b"val").is_none()
    }

    // Reconstruct the series controls that gave the point its starting style.
    // Both workbook writers check the resulting chart bytes before emitting it.
    pub(crate) fn finish_point_dump(&self, xml: &[u8], props: &mut crate::Props<'static>) {
        use crate::Key;
        use memchr::memmem::find;
        let Some(series) = self
            .chart
            .as_ref()
            .and_then(|c| c.plot_area.type_groups.first())
            .and_then(|g| g.common().series.first())
        else {
            return;
        };
        let Some(start) = find(xml, b"<c:dPt>") else {
            return;
        };
        let prefix = &xml[..start];
        if let Some(value) = self.series_value(0, "invertIfNeg")
            && find(prefix, b"<c:invertIfNegative ").is_some()
        {
            props.push(Key::wire("invertIfNeg"), value.to_string());
        }
        // Reapplying the inherited fill explicitly would turn off inversion
        // on a negative column with a new outline. A missing flag means that
        // Office inverts the column, so it needs the same care as a set one.
        let inverting = self
            .chart
            .as_ref()
            .and_then(|c| c.plot_area.type_groups.first())
            .is_some_and(|g| {
                matches!(
                    g,
                    TypeGroup::Bar(_) | TypeGroup::Bar3D(_) | TypeGroup::Bubble(_)
                )
            });
        if inverting {
            let tail = &xml[start..];
            for (point, at) in series
                .data_points
                .iter()
                .zip(memchr::memmem::find_iter(tail, b"<c:dPt>"))
            {
                let end = find(&tail[at..], b"</c:dPt>").map_or(tail.len(), |n| at + n);
                let missing = find(&tail[at..end], b"<c:invertIfNegative").is_none();
                if (missing || point.invert_if_negative) && point.index < u32::from(SERIES / 4) {
                    let slot = point.index as usize * 4;
                    if props.get(Key::wire(NAMES[slot + 1])).is_some()
                        && props.get(Key::wire(NAMES[slot])).and_then(|v| v.as_text())
                            == self.series[0].color.as_deref()
                    {
                        props.retain(&mut |k, _| k != NAMES[slot]);
                    }
                }
            }
        }
        // A shared symbol without a size uses Office's implicit size. The
        // numbered symbol command would supply the automatic size instead.
        let Some(symbol) = series.marker_symbol else {
            return;
        };
        let symbol = symbol.xml_value();
        let marker = if let Some(size) = series.marker_size {
            let Some(start) = find(prefix, b"<c:marker>") else {
                return;
            };
            let block = &prefix[start..];
            let Some(end) = find(block, b"</c:marker>") else {
                return;
            };
            if find(&block[..end], b"<c:spPr xmlns:c=").is_none() {
                return;
            }
            let Some(color) = self.series_value(0, "markerColor") else {
                return;
            };
            format!("{symbol}:{size}:{color}")
        } else {
            symbol.to_owned()
        };
        props.retain(&mut |k, _| {
            !(matches!(k, "marker" | "showMarker" | "showMarkers")
                || k.starts_with("series") && k.ends_with(".marker")
                || series.marker_size.is_some() && matches!(k, "markerColor" | "markerSize"))
        });
        props.push(Key::wire("marker"), marker);
    }

    // The palette writer declares the namespaces on every slice shape.
    // Individually edited slices use the root bindings. A palette applied to
    // sparse overrides would also color the intervening slices.
    pub(crate) fn individual_slices(&self, xml: &[u8]) -> bool {
        if !self
            .variant
            .is_some_and(|v| matches!(v.kind, Kind::Pie | Kind::Doughnut))
        {
            return false;
        }
        let Some(start) = memchr::memmem::find(xml, b"<c:dPt>") else {
            return false;
        };
        let point = &xml[start..];
        let end = memchr::memmem::find(point, b"</c:dPt>").unwrap_or(point.len());
        memchr::memmem::find(&point[..end], b"<c:spPr xmlns:c=").is_none()
    }
}

// A chart-wide symbol and a numbered symbol both write c:ser/c:marker.
// Reject the second assignment in either order, before switching any defaults.
pub(super) fn check_markers(keys: &[FormatKey], key: FormatKey) -> Result<()> {
    use FormatKey::{Detail, Marker, Series, ShowMarkers};
    let conflict = match key {
        Detail(SERIES..) => keys
            .iter()
            .any(|k| matches!(k, Marker | ShowMarkers | Series(1))),
        Marker | ShowMarkers | Series(1) => keys.iter().any(|k| matches!(k, Detail(SERIES..))),
        _ => false,
    };
    if conflict {
        return Err(admission::unsupported(
            admission::property(key),
            "set a shared marker or individual series markers in one command",
        ));
    }
    Ok(())
}
