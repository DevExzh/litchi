//! Shared series property admission and projection for classic charts.
use super::*;
use crate::node::Value;
use crate::registry::{Access, Constraint, Entry, Operation, Table};
use ValueType::{Bool, Int, Number, Text};
use litchi_drawingml::chart::edit::SeriesFormat as F;
use litchi_drawingml::chart::series::{ErrorBarValueType as Bars, TrendlineType as Trend};

#[derive(Clone, Copy)]
enum Setter {
    Name,
    Values,
    Categories,
    Color,
    BubbleSize,
    BubbleSizeRef,
    Style,
}

const fn field(name: &'static str, ty: ValueType, setter: Setter) -> Entry<Setter> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: match setter {
            Setter::Style => Access::Set(setter),
            Setter::BubbleSize | Setter::BubbleSizeRef => Access::Add(setter),
            _ => Access::SetAndAdd(setter),
        },
        constraint: Constraint::None,
        clear: false,
    }
}
const fn read(name: &'static str, ty: ValueType) -> Entry<Setter> {
    Entry::read(PropSpec::new(name, ty))
}
const ENTRIES: [Entry<Setter>; 26] = [
    field("name", Text, Setter::Name),
    Entry {
        constraint: Constraint::NotEmpty,
        ..field("values", Text, Setter::Values)
    },
    field("categories", Text, Setter::Categories),
    Entry {
        clear: true,
        constraint: Constraint::NotEmpty,
        ..field("color", Text, Setter::Color)
    },
    field("marker", Text, Setter::Style),
    field("markerSize", Int, Setter::Style),
    field("markerColor", Text, Setter::Style),
    field("smooth", Bool, Setter::Style),
    field("lineWidth", Number, Setter::Style),
    field("lineDash", Text, Setter::Style),
    field("invertIfNeg", Bool, Setter::Style),
    field("errBars", Text, Setter::Style),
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
    field("bubbleSize", Text, Setter::BubbleSize),
    field("bubbleSizeRef", Text, Setter::BubbleSizeRef),
];
static SERIES_WRITE_TABLE: Table<Setter, 26, 2> = Table::new(
    ENTRIES,
    [
        alias(&ENTRIES, "title", "name"),
        alias(&ENTRIES, "marker.color", "markerColor"),
    ],
);
pub(crate) const SERIES_PROPS: &[PropSpec; 26] = &SERIES_WRITE_TABLE.readable();

#[cfg(feature = "xlsb")]
static CHART_STYLES: [Entry<Setter>; SERIES_CHART_PROPS.len()] = {
    let mut entries = [ENTRIES[0]; SERIES_CHART_PROPS.len()];
    let mut i = 0;
    while i < entries.len() {
        let spec = SERIES_CHART_PROPS[i].1;
        entries[i] = field(spec.name, spec.ty, Setter::Style);
        i += 1;
    }
    entries
};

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
            .find(|(_, s)| s.index == summary.index)?;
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
        "markerSize" => {
            let Some(Scalar::Int(n)) = scalar else {
                return Err(bad());
            };
            out.push(size(u8::try_from(n).map_err(|_| bad())?)?);
        },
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

/// A cache retains the range's cardinality. Empty points occupy positions
/// but do not emit a c:pt. Empty formats indicate text categories.
#[derive(Debug, Default, Clone)]
pub(crate) struct RangeCache {
    pub(crate) points: Vec<String>,
    pub(crate) formula: Option<String>,
    pub(crate) formats: Vec<String>,
}

impl RangeCache {
    // Authoring needs a dense vector for layout. The original sparse cache
    // replaces this projection before the host publishes the chart.
    pub(crate) fn numbers(&self, key: &'static str) -> Result<Vec<f64>> {
        self.points
            .iter()
            .map(|v| {
                if v.is_empty() {
                    Ok(0.)
                } else {
                    v.parse::<f64>()
                        .ok()
                        .filter(|n| n.is_finite())
                        .ok_or_else(|| invalid("expected numeric range data", key))
                }
            })
            .collect()
    }
}

#[derive(Debug)]
pub(crate) struct Source {
    pub(super) index: u32,
    pub(super) key: &'static str,
    pub(super) target: litchi_drawingml::chart::edit::SeriesData,
    pub(super) cache: RangeCache,
}
impl ChartEdit {
    pub(crate) fn source(&mut self, index: u32, key: &'static str, cache: RangeCache) {
        use litchi_drawingml::chart::edit::SeriesData;
        let target = match key {
            "categories" => SeriesData::Categories,
            "bubbleSizeRef" => SeriesData::BubbleSize,
            _ => SeriesData::Values,
        };
        self.sources.push(Source {
            index,
            key,
            target,
            cache,
        });
    }

    /// A missing index selects all applicable series on a worksheet chart.
    pub(crate) fn set_series(
        &mut self,
        index: Option<u32>,
        key: &str,
        value: &crate::PropValue<'_>,
    ) -> Result<()> {
        #[cfg(feature = "xlsb")]
        if index.is_none() {
            let entry = CHART_STYLES
                .iter()
                .find(|e| e.spec.name.eq_ignore_ascii_case(key))
                .ok_or_else(|| {
                    Error::new(
                        Code::UnsupportedProperty,
                        "set series formatting separately",
                    )
                })?;
            return self.assign_series(index, entry, value);
        }
        let (_, entry) = SERIES_WRITE_TABLE
            .resolve(key)
            .map_err(|e| e.with_property_wire(key.to_owned()))?;
        self.assign_series(index, entry, value)
    }

    fn assign_series(
        &mut self,
        index: Option<u32>,
        entry: &Entry<Setter>,
        value: &crate::PropValue<'_>,
    ) -> Result<()> {
        let key = entry.spec.name;
        entry.prepare(Operation::Set, value, |setter, scalar| {
            let text = match scalar {
                Some(Scalar::Text(v) | Scalar::Token(v)) => Some(v),
                _ => None,
            };
            if matches!(setter, Setter::Values | Setter::Categories)
                && text.is_some_and(is_range_reference)
            {
                return Err(range_refused(key));
            }
            let id = || index.ok_or_else(|| missing_series(key));
            match setter {
                Setter::Name => self.series_names.push((id()?, text.map(str::to_owned))),
                Setter::Values => self
                    .series_values
                    .push((id()?, parse_values(text.unwrap_or_default(), key)?)),
                Setter::Categories => self.source(
                    id()?,
                    key,
                    RangeCache {
                        points: parse_list(text.unwrap_or_default(), key)?,
                        ..RangeCache::default()
                    },
                ),
                Setter::Color => self
                    .series_colors
                    .push((id()?, text.map(|c| parse_color(c, key)).transpose()?)),
                Setter::Style => self
                    .formats
                    .extend(formats(key, scalar)?.into_iter().map(|f| (index, key, f))),
                _ => return Err(invalid("unsupported series property", key)),
            }
            Ok(())
        })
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

type RangeReader<'a> = dyn FnMut(&str, &'static str) -> Result<RangeCache> + 'a;

impl ChartEdit {
    pub(crate) fn append(
        summary: &Summary,
        node: &crate::NewNode<'_>,
        mut range: Option<&mut RangeReader<'_>>,
    ) -> Result<Self> {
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

        let index = summary.series.len();
        let id = u32::try_from(index).map_err(|_| missing_series("values"))?;
        let mut assigned = Assigned::default();
        for (k, v) in node.props().iter() {
            let (i, e) = SERIES_WRITE_TABLE.resolve(k.as_str())?;
            if !assigned.insert(i) {
                return Err(invalid("duplicate series property", e.spec.name));
            }
            let key = e.spec.name;
            e.prepare(Operation::Add, v, |setter, value| {
                let Some(Scalar::Text(text)) = value else {
                    return Err(invalid("expected series data", key));
                };
                let text = bounded(text, key)?;
                match setter {
                    Setter::Name => name = Some(text.to_owned()),
                    Setter::Color => color = Some(argb(text, key)?),
                    Setter::Values if is_range_reference(text) => {
                        let cache = range.as_mut().ok_or_else(|| range_refused(key))?(text, key)?;
                        values = Some(cache.numbers(key)?);
                        edit.source(id, key, cache);
                    },
                    Setter::Values => values = Some(parse_values(text, key)?),
                    Setter::Categories => extra.categories = Some(text.to_owned()),
                    Setter::BubbleSize => extra.sizes = Some(text.to_owned()),
                    Setter::BubbleSizeRef => extra.reference = Some(text.to_owned()),
                    _ => return Err(invalid("unsupported series property", key)),
                }
                Ok(())
            })?;
        }
        let values = values.ok_or_else(|| {
            Error::new(Code::MissingProperty, "a new series requires values")
                .with_property_wire("values")
        })?;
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
        if let Some(labels) = extra.categories {
            if is_range_reference(&labels) {
                let key = "categories";
                let cache = range.as_mut().ok_or_else(|| range_refused(key))?(&labels, key)?;
                if cache.points.len() != spec.series()[index].values.len() {
                    return Err(invalid("categories must match the series points", key));
                }
                edit.source(id, key, cache);
            } else {
                spec = spec.with_series_categories(index, parse_list(&labels, "categories")?, None);
            }
        }
        let mut reference = extra.reference;
        let sizes = match extra.sizes {
            Some(s) if is_range_reference(&s) => {
                if reference.replace(s).is_some() {
                    return Err(invalid("duplicate bubble size range", "bubbleSize"));
                }
                None
            },
            Some(s) => Some(parse_values(&s, "bubbleSize")?),
            None => None,
        };
        if sizes.is_some() || reference.is_some() {
            spec = edit.bubble(spec, id, sizes, reference, range)?;
        }
        edit.data_replaced = true;
        edit.rebuild = Some(spec);
        Ok(edit)
    }
}

#[derive(Debug, Default)]
struct Extra {
    sizes: Option<String>,
    reference: Option<String>,
    categories: Option<String>,
}
impl ChartEdit {
    fn bubble(
        &mut self,
        mut spec: Spec,
        id: u32,
        mut sizes: Option<Vec<f64>>,
        reference: Option<String>,
        range: Option<&mut RangeReader<'_>>,
    ) -> Result<Spec> {
        let index = id as usize;
        if spec.variant().kind != Kind::Bubble {
            return Err(invalid("bubble sizes require a bubble chart", "bubbleSize"));
        }
        let key = "bubbleSizeRef";
        let points = spec
            .series()
            .get(index)
            .ok_or_else(|| missing_series(key))?
            .values
            .len();
        if let Some(reference) = reference {
            if let Some(resolve) = range {
                let cache = resolve(&reference, key)?;
                let cells = cache.numbers(key)?;
                if sizes
                    .as_ref()
                    .is_some_and(|v| *v != cells || cache.points.iter().any(String::is_empty))
                {
                    return Err(invalid(
                        "bubble sizes differ from the referenced cells",
                        key,
                    ));
                }
                sizes = Some(cells);
                self.source(id, key, cache);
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
            spec = spec.with_bubble_sizes(index, sizes, None);
        }
        spec.validate().map_err(|e| {
            Error::new(Code::InvalidValue, e.to_string()).with_property_wire("bubbleSize")
        })?;
        Ok(spec)
    }
}

/// Series numbers in input are one-based. A plain switch selects the last
/// series when there is another series to keep on the primary axis.
pub(super) fn axis_indices(text: &str, count: usize) -> Result<Vec<usize>> {
    let text = text.trim();
    if text.is_empty() || text.eq_ignore_ascii_case("none") || text.eq_ignore_ascii_case("false") {
        return Ok(Vec::new());
    }
    if text.eq_ignore_ascii_case("true") {
        return Ok(if count > 1 {
            vec![count - 1]
        } else {
            Vec::new()
        });
    }
    let mut result = Vec::new();
    for token in text.split(',') {
        let token = token.trim();
        let n = token
            .strip_prefix("series")
            .or_else(|| token.strip_prefix("Series"))
            .unwrap_or(token);
        let index = n
            .parse::<usize>()
            .ok()
            .filter(|&i| (1..=count).contains(&i))
            .ok_or_else(|| {
                invalid(
                    "expected a one-based series number in this chart",
                    "secondaryAxis",
                )
            })?
            - 1;
        if !result.contains(&index) {
            result.push(index);
        }
    }
    Ok(result)
}
