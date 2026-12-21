//! Shared series property admission and projection for classic charts.
use super::*;
use crate::node::Value;
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use ValueType::{Bool, Int, Number, Text};
use litchi_drawingml::chart::edit::SeriesFormat as F;
use litchi_drawingml::chart::series::{ErrorBarValueType as Bars, TrendlineType as Trend};

const fn field(name: &'static str, ty: ValueType, add: bool) -> Entry<&'static str> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: if add {
            Access::SetAndAdd(name)
        } else {
            Access::Set(name)
        },
        constraint: Constraint::None,
        clear: false,
    }
}
const fn read(name: &'static str, ty: ValueType) -> Entry<&'static str> {
    Entry::read(PropSpec::new(name, ty))
}
pub(crate) const SERIES_WRITE_TABLE: Table<&str, 26, 2> = Table::new(
    [
        field("name", Text, true),
        Entry {
            constraint: Constraint::NotEmpty,
            ..field("values", Text, true)
        },
        field("categories", Text, true),
        Entry {
            clear: true,
            constraint: Constraint::NotEmpty,
            ..field("color", Text, true)
        },
        field("marker", Text, false),
        field("markerSize", Int, false),
        field("markerColor", Text, false),
        field("smooth", Bool, false),
        field("lineWidth", Number, false),
        field("lineDash", Text, false),
        field("invertIfNeg", Bool, false),
        field("errBars", Text, false),
        read("alpha", Int),
        read("outlineColor", Text),
        read("dataLabels.numFmt", Text),
        read("dataLabels.separator", Text),
        read("scatterStyle", Text),
        read("secondaryAxis", Bool),
        read("trendline.dispEq", Bool),
        read("trendline.dispRSqr", Bool),
        read("nameRef", Text),
        read("valuesRef", Text),
        read("categoriesRef", Text),
        read("x", Text),
        Entry {
            access: Access::Add("bubbleSize"),
            ..read("bubbleSize", Text)
        },
        Entry {
            access: Access::Add("bubbleSizeRef"),
            ..read("bubbleSizeRef", Text)
        },
    ],
    [
        Alias {
            name: "title",
            entry: 0,
        },
        Alias {
            name: "marker.color",
            entry: 6,
        },
    ],
);
pub(crate) const SERIES_PROPS: &[PropSpec] = &SERIES_WRITE_TABLE.readable();

fn shape_attr(
    shape: Option<&litchi_drawingml::chart::ShapeProperties>,
    path: &str,
    attr: &[u8],
) -> Option<String> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(shape?.as_xml());
    reader.config_mut().expand_empty_elements = true;
    let mut depth = 0usize;
    let mut matched = 0usize;
    loop {
        match reader.read_event().ok()? {
            Event::Start(e) => {
                if depth == matched + 1 {
                    let mut names = path.split_ascii_whitespace().skip(matched);
                    if names
                        .next()
                        .is_some_and(|n| n.as_bytes() == e.local_name().as_ref())
                    {
                        if names.next().is_none() {
                            return String::from_utf8(
                                e.try_get_attribute(attr).ok()??.value.into_owned(),
                            )
                            .ok();
                        }
                        matched += 1;
                    }
                }
                depth += 1;
            },
            Event::End(_) => {
                depth = depth.checked_sub(1)?;
                matched = matched.min(depth.saturating_sub(1));
            },
            Event::Eof => return None,
            _ => {},
        }
    }
}

impl Summary {
    pub(crate) fn series_value(&self, position: usize, key: &str) -> Option<Value<'static>> {
        let summary = self.series.get(position)?;
        match key {
            "name" => return Some(text_value(summary.name.as_ref()?)),
            "values" => return Some(text_value(join_values(&summary.values))),
            "categories" => {
                return (!summary.categories.is_empty())
                    .then(|| text_value(summary.categories.join(",")));
            },
            "color" => return Some(text_value(summary.color.as_ref()?)),
            _ => {},
        }
        let groups = &self.chart.as_ref()?.plot_area.type_groups;
        let (group, s) = groups
            .iter()
            .flat_map(|g| g.common().series.iter().map(move |s| (g, s)))
            .nth(position)?;
        let shape = s.shape_properties.as_ref();
        let hex = |v: String| text_value(format!("#{}", v.to_ascii_uppercase()));
        let labels = || {
            s.data_labels
                .as_ref()
                .or(group.common().data_labels.as_ref())
        };
        Some(match key {
            "marker" => text_value(s.marker_symbol?.xml_value()),
            "markerSize" => Value::Int(s.marker_size?.into()),
            "markerColor" => hex(shape_attr(
                s.marker_shape_properties.as_ref(),
                "solidFill srgbClr",
                b"val",
            )?),
            "smooth" if matches!(group, TypeGroup::Line(_) | TypeGroup::Scatter(_)) => {
                Value::Bool(s.smooth)
            },
            "lineWidth" => {
                Value::number(shape_attr(shape, "ln", b"w")?.parse::<f64>().ok()? / 12700.0)?
            },
            "lineDash" => text_value(shape_attr(shape, "ln prstDash", b"val")?),
            "invertIfNeg"
                if matches!(
                    group,
                    TypeGroup::Bar(_) | TypeGroup::Bar3D(_) | TypeGroup::Bubble(_)
                ) =>
            {
                Value::Bool(s.invert_if_negative)
            },
            "errBars" => text_value(match s.error_bars.first()?.value_type {
                Bars::Fixed => "fixedVal",
                Bars::Percentage => "percentage",
                Bars::StdDev => "stdDev",
                Bars::StdErr => "stdErr",
                Bars::Custom => "cust",
            }),
            "alpha" => Value::Int(
                [
                    "solidFill srgbClr alpha",
                    "solidFill schemeClr alpha",
                    "ln solidFill srgbClr alpha",
                    "ln solidFill schemeClr alpha",
                ]
                .iter()
                .find_map(|p| shape_attr(shape, p, b"val"))?
                .parse()
                .ok()?,
            ),
            "outlineColor" => shape_attr(shape, "ln solidFill srgbClr", b"val")
                .map(hex)
                .or_else(|| shape_attr(shape, "ln solidFill schemeClr", b"val").map(text_value))?,
            "dataLabels.numFmt" => text_value(&labels()?.number_format.as_ref()?.format_code),
            "dataLabels.separator" => text_value(labels()?.separator.as_ref()?),
            "scatterStyle" => {
                if let TypeGroup::Scatter(g) = group {
                    text_value(g.style.xml_value())
                } else {
                    return None;
                }
            },
            "secondaryAxis" => Value::Bool(group.common().axis_ids.get(1).is_some_and(|id| {
                self.axes
                    .iter()
                    .filter(|a| a.role == Role::Value)
                    .skip(1)
                    .any(|a| a.id == *id)
            })),
            "trendline.dispEq" => Value::Bool(s.trendlines.first()?.display_equation),
            "trendline.dispRSqr" => Value::Bool(s.trendlines.first()?.display_r_squared),
            "trendline" => text_value(match s.trendlines.first()?.trendline_type {
                Trend::Linear => "linear",
                Trend::Logarithmic => "log",
                Trend::Exponential => "exp",
                Trend::Polynomial => "poly",
                Trend::Power => "power",
                Trend::MovingAverage => "movingAvg",
            }),
            "nameRef" => {
                if let TitleText::Reference(r) = s.title.as_ref()? {
                    text_value(&r.formula)
                } else {
                    return None;
                }
            },
            "valuesRef" => text_value(
                &s.values
                    .as_ref()
                    .or(s.y_values.as_ref())?
                    .source_ref
                    .as_ref()?
                    .formula,
            ),
            "categoriesRef" => text_value(
                &s.categories
                    .as_ref()
                    .and_then(|d| d.source_ref.as_ref())
                    .or_else(|| s.x_values.as_ref()?.source_ref.as_ref())?
                    .formula,
            ),
            "x" => text_value(join_values(&s.x_values.as_ref()?.values)),
            "bubbleSize" => text_value(join_values(&s.bubble_sizes.as_ref()?.values)),
            "bubbleSizeRef" => text_value(&s.bubble_sizes.as_ref()?.source_ref.as_ref()?.formula),
            _ => return None,
        })
    }
}

fn dash(text: &str) -> Result<PresetDash> {
    match text.to_ascii_lowercase().as_str() {
        "longdash" => Ok(PresetDash::LargeDash),
        "dashdotdot" => Ok(PresetDash::SystemDashDotDot),
        _ => PresetDash::from_token_ignore_case(text)
            .ok_or_else(|| invalid("unknown line dash", "lineDash")),
    }
}

pub(super) fn formats(key: &'static str, scalar: Option<Scalar<'_>>) -> Result<Vec<F>> {
    let bad = || invalid("invalid series formatting value", key);
    let text = match scalar {
        Some(Scalar::Text(v) | Scalar::Token(v)) => v.trim(),
        _ => "",
    };
    let flag = matches!(scalar, Some(Scalar::Bool(true)));
    let numeric = match scalar {
        Some(Scalar::Int(n)) => n as f64,
        Some(Scalar::Number(n)) => n,
        _ => f64::NAN,
    };
    let scaled = |n: f64, factor: f64, max: f64| -> Result<u32> {
        if !(0.0..=max).contains(&n) {
            return Err(bad());
        }
        Ok((n * factor).round() as u32)
    };
    let number = |s: &str| {
        s.parse::<f64>()
            .ok()
            .filter(|v| v.is_finite() && *v >= 0.0)
            .ok_or_else(bad)
    };
    let size = |n: u8| {
        if (2..=72).contains(&n) {
            Ok(F::MarkerSize(n))
        } else {
            Err(bad())
        }
    };
    let mut out = Vec::new();
    let none = text.eq_ignore_ascii_case("none");
    match key {
        "marker" => {
            let mut parts = text.split(':');
            out.push(F::Marker(marker(parts.next().unwrap_or_default())?));
            if let Some(n) = parts.next() {
                out.push(size(n.parse().map_err(|_| bad())?)?);
            }
            if let Some(c) = parts.next() {
                out.push(F::MarkerColor(rgb(c, key)?));
            }
            if parts.next().is_some() {
                return Err(bad());
            }
        },
        "showMarker" | "showMarkers" => out.push(F::Marker(if flag {
            MarkerStyle::Auto
        } else {
            MarkerStyle::None
        })),
        "markerSize" => out.push(size(numeric as u8)?),
        "markerColor" => out.push(F::MarkerColor(rgb(text, key)?)),
        "lineWidth" => out.push(F::Width(scaled(numeric, 12700., 1584.)?)),
        "lineDash" => out.push(F::Dash(dash(text)?)),
        "smooth" => out.push(F::Smooth(flag)),
        "invertIfNeg" => out.push(F::Invert(flag)),
        "transparency" => out.push(F::Alpha(scaled(100. - numeric, 1000., 100.)?)),
        "seriesOutline" if none => out.push(F::Outline(None)),
        "seriesOutline" => {
            let mut parts = text.split([':', '-']);
            out.push(F::Outline(Some(rgb(
                parts.next().unwrap_or_default(),
                key,
            )?)));
            if let Some(w) = parts.next() {
                out.push(F::Width(scaled(number(w)?, 12700., 1584.)?));
            }
            if let Some(d) = parts.next() {
                out.push(F::Dash(dash(d)?));
            }
            if parts.next().is_some() {
                return Err(bad());
            }
        },
        "seriesShadow" if none => out.push(F::Shadow(None)),
        "seriesShadow" => {
            let parts = text.split('-').collect::<Vec<_>>();
            let [color, blur, angle, dist, opacity] = parts.as_slice() else {
                return Err(bad());
            };
            out.push(F::Shadow(Some((
                rgb(color, key)?,
                scaled(number(blur)?, 12700., 1584.)?,
                scaled(number(dist)?, 12700., 1584.)?,
                scaled(number(angle)?, 60000., 359.99999)?,
                scaled(number(opacity)?, 1000., 100.)?,
            ))));
        },
        "errBars" if none => out.push(F::ErrorBars(None)),
        "errBars" => {
            let (kind, value) = text.split_once(':').unwrap_or((text, "1"));
            let ty = match kind.to_ascii_lowercase().as_str() {
                "fixed" | "fixedvalue" | "fixedval" => Bars::Fixed,
                "percent" | "percentage" | "pct" => Bars::Percentage,
                "stddev" | "standarddeviation" => Bars::StdDev,
                "stderr" | "standarderror" => Bars::StdErr,
                _ => return Err(bad()),
            };
            out.push(F::ErrorBars(Some((ty, number(value)?))));
        },
        "trendline" if none => out.push(F::Trend(None)),
        "trendline" => {
            let mut parts = text.split(':');
            let ty = match parts
                .next()
                .unwrap_or_default()
                .to_ascii_lowercase()
                .as_str()
            {
                "linear" => Trend::Linear,
                "exp" | "exponential" => Trend::Exponential,
                "log" | "logarithmic" => Trend::Logarithmic,
                "poly" | "polynomial" => Trend::Polynomial,
                "power" => Trend::Power,
                "movingavg" | "moving" | "movingaverage" => Trend::MovingAverage,
                _ => return Err(bad()),
            };
            let (order, f, b) = match (parts.next(), parts.next(), parts.next()) {
                (None, None, None) => (2, 0., 0.),
                (Some(n), None, None) if matches!(ty, Trend::Polynomial | Trend::MovingAverage) => {
                    (n.parse().map_err(|_| bad())?, 0., 0.)
                },
                (Some(f), Some(b), None) => (2, number(f)?, number(b)?),
                _ => return Err(bad()),
            };
            out.push(F::Trend(Some((ty, order, f, b))));
        },
        _ => return Err(bad()),
    }
    Ok(out)
}

#[derive(Debug)]
pub(crate) struct Source {
    pub(super) index: u32,
    pub(super) key: &'static str,
    pub(super) target: litchi_drawingml::chart::edit::SeriesData,
    pub(super) points: Vec<String>,
    pub(super) formula: Option<String>,
}
impl ChartEdit {
    pub(crate) fn source(
        &mut self,
        index: u32,
        key: &'static str,
        text: &str,
        formula: Option<String>,
    ) -> Result<()> {
        use litchi_drawingml::chart::edit::SeriesData;
        let target = if key == "categories" {
            SeriesData::Categories
        } else {
            SeriesData::Values
        };
        self.sources.push(Source {
            index,
            key,
            target,
            points: parse_list(text, key)?,
            formula,
        });
        Ok(())
    }

    pub(crate) fn series(
        &mut self,
        index: u32,
        key: &'static str,
        scalar: Option<Scalar<'_>>,
    ) -> Result<()> {
        let text = match scalar {
            Some(Scalar::Text(v) | Scalar::Token(v)) => Some(v),
            _ => None,
        };
        if matches!(key, "values" | "categories") && text.is_some_and(is_range_reference) {
            return Err(range_refused(key));
        }
        match key {
            "name" => self.series_names.push((index, text.map(str::to_owned))),
            "values" => self
                .series_values
                .push((index, parse_values(text.unwrap_or_default(), key)?)),
            "categories" => self.source(index, key, text.unwrap_or_default(), None)?,
            "color" => self
                .series_colors
                .push((index, text.map(|c| parse_color(c, key)).transpose()?)),
            _ => self.formats.extend(
                formats(key, scalar)?
                    .into_iter()
                    .map(|f| (Some(index), key, f)),
            ),
        }
        Ok(())
    }
    pub(crate) fn numbered_set(
        &mut self,
        summary: &Summary,
        number: u8,
        text: String,
    ) -> Result<()> {
        let number = usize::from(number) + 1;
        if is_range_reference(&text) {
            return Err(range_refused(NUMBERED_SERIES[number - 1]));
        }
        let values = if let Some((name, values)) = text.rsplit_once(':') {
            self.dotted_series(summary, number, SeriesField::Name, Some(name.to_owned()))?;
            values.to_owned()
        } else {
            text
        };
        self.dotted_series(summary, number, SeriesField::Values, Some(values))
    }
}

pub(crate) fn series_kind(name: &str) -> bool {
    ["series", "chart-series", "chartseries"]
        .iter()
        .any(|v| name.eq_ignore_ascii_case(v))
}

pub(super) type RangeReader<'a> = dyn FnMut(&str, &'static str) -> Result<(String, String)> + 'a;

impl ChartEdit {
    pub(crate) fn append(
        summary: &Summary,
        node: &crate::NewNode<'_>,
        mut range: Option<&mut RangeReader<'_>>,
    ) -> Result<Self> {
        use crate::registry::Operation;
        if !matches!(node.placement(), None | Some(crate::Placement::End))
            || summary.extended
            || summary.series.is_empty()
            || summary.variant.is_none_or(|v| {
                matches!(
                    v.kind,
                    Kind::Combo | Kind::Pie | Kind::Doughnut | Kind::Stock
                )
            })
        {
            return Err(not_authored("series"));
        }
        let mut edit = Self::default();
        let mut name = None;
        let mut values = None;
        let mut extra = Extra::default();
        let mut color = None;

        let mut values_ref = None;
        let mut assigned = Assigned::default();
        for (k, v) in node.props().iter() {
            let (i, e) = SERIES_WRITE_TABLE.resolve(k.as_str())?;
            if !assigned.insert(i) {
                return Err(invalid("duplicate series property", e.spec.name));
            }
            e.prepare(Operation::Add, v, |key, value| {
                let Some(Scalar::Text(text)) = value else {
                    return Err(invalid("expected series data", key));
                };
                let text = bounded(text, key)?;
                match key {
                    "name" => name = Some(text.to_owned()),
                    "color" => color = Some(argb(text, key)?),
                    "values" if is_range_reference(text) => {
                        if summary
                            .variant
                            .is_some_and(|v| matches!(v.kind, Kind::Bubble | Kind::Scatter))
                        {
                            return Err(range_refused(key));
                        }
                        let (cached, reference) =
                            range.as_mut().ok_or_else(|| range_refused(key))?(text, key)?;
                        values = Some(parse_values(&cached, key)?);
                        values_ref = Some(reference);
                    },
                    "values" => values = Some(parse_values(text, key)?),
                    "categories" => extra.categories = Some(text.to_owned()),
                    "bubbleSize" => extra.sizes = Some(text.to_owned()),
                    "bubbleSizeRef" => extra.reference = Some(text.to_owned()),
                    _ => return Err(invalid("unsupported series property", key)),
                }
                Ok(())
            })?;
        }
        let values = values.ok_or_else(|| {
            Error::new(Code::MissingProperty, "a new series requires values")
                .with_property_wire("values")
        })?;
        let index = summary.series.len();
        let mut series = Series::new(
            name.unwrap_or_else(|| format!("Series {}", index + 1)),
            values,
        );
        series.color = color;
        let mut spec = summary
            .spec()
            .ok_or_else(|| not_authored("series"))?
            .clone()
            .with_series(series);
        if let Some(reference) = values_ref {
            spec = spec.with_series_reference(index, reference, None);
        }
        spec = extra.apply(spec, index, &mut range)?;
        edit.data_replaced = true;
        edit.rebuild = Some(spec);
        Ok(edit)
    }
}

#[derive(Debug, Default)]
pub(super) struct Extra {
    pub(super) sizes: Option<String>,
    pub(super) reference: Option<String>,
    pub(super) categories: Option<String>,
}
impl Extra {
    pub(super) fn is_empty(&self) -> bool {
        self.sizes.is_none() && self.reference.is_none() && self.categories.is_none()
    }
    pub(super) fn apply(
        self,
        mut spec: Spec,
        index: usize,
        range: &mut Option<&mut RangeReader<'_>>,
    ) -> Result<Spec> {
        if let Some(labels) = self.categories {
            let (labels, formula) = if is_range_reference(&labels) {
                let (cached, r) = range.as_mut().ok_or_else(|| range_refused("categories"))?(
                    &labels,
                    "categories",
                )?;
                (cached, Some(r))
            } else {
                (labels, None)
            };
            spec = spec.with_series_categories(index, parse_list(&labels, "categories")?, formula);
        }
        let mut reference = self.reference;
        let sizes = match self.sizes {
            Some(s) if is_range_reference(&s) => {
                if reference.is_some() {
                    return Err(invalid("duplicate bubble size range", "bubbleSize"));
                }
                reference = Some(s);
                None
            },
            Some(s) => Some(parse_values(&s, "bubbleSize")?),
            None => None,
        };
        if sizes.is_none() && reference.is_none() {
            return Ok(spec);
        }
        bubble(spec, index, sizes, reference, range)
    }
}

fn bubble(
    mut spec: Spec,
    index: usize,
    mut sizes: Option<Vec<f64>>,
    reference: Option<String>,
    range: &mut Option<&mut RangeReader<'_>>,
) -> Result<Spec> {
    let key = "bubbleSizeRef";
    let points = spec
        .series()
        .get(index)
        .ok_or_else(|| missing_series(key))?
        .values
        .len();
    let mut formula = None;
    if let Some(reference) = reference {
        if let Some(resolve) = range {
            let (cached, absolute) = resolve(&reference, key)?;
            let cells = parse_values(&cached, key)?;
            if sizes.as_ref().is_some_and(|v| *v != cells) {
                return Err(invalid(
                    "bubble sizes differ from the referenced cells",
                    key,
                ));
            }
            sizes = Some(cells);
            formula = Some(absolute);
        } else {
            let col = litchi_drawingml::chart::authoring::column_name(index * 3 + 2);
            if !reference
                .replace('$', "")
                .eq_ignore_ascii_case(&format!("Sheet1!{col}2:{col}{}", points + 1))
                || sizes.is_none()
            {
                return Err(range_refused(key));
            }
        }
    }
    if let Some(sizes) = sizes {
        spec = spec.with_bubble_sizes(index, sizes, formula);
    }
    spec.validate().map_err(|e| {
        Error::new(Code::InvalidValue, e.to_string()).with_property_wire("bubbleSize")
    })?;
    Ok(spec)
}
