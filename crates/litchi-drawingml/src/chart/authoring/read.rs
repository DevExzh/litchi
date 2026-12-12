//! Reading a chart part back into the [`Spec`] that writes it.
//!
//! A host that changes what a source-preserving edit cannot (a chart's
//! family, all of its data) rebuilds the part from its spec. [`read`]
//! recovers that spec from a `c:chartSpace` or `cx:chartSpace` part, with
//! its formatting where the spec has a field for it, and
//! [`Parsed::is_authored`] tells whether the rebuild keeps everything the
//! chart model reads, so a host can refuse to rebuild a chart it would
//! otherwise simplify.

use super::{Appearance, Binding, Kind, Labels, Series, Spec, Variant};
use crate::chart::Limits;
use crate::chart::axis::Axis;
use crate::chart::data::TitleText;
use crate::chart::model::{Chart, ShapeProperties};
use crate::chart::plot_area::TypeGroup;
use crate::chart::types::{RadarStyle, ScatterStyle};
use crate::color::{Argb, Rgb};
use crate::{Error, Result};

/// A chart part read back as the spec that produces it.
#[derive(Debug, Clone, PartialEq)]
pub struct Parsed {
    /// The chart as an authoring spec.
    pub spec: Spec,
    /// The relationship ID of the chart's embedded workbook
    /// (`c:externalData` or `cx:externalData`), if any.
    pub external_data: Option<String>,
}

impl Parsed {
    /// Whether rebuilding the chart from [`Self::spec`] keeps everything the
    /// chart model reads from `xml`: for a `cx:chartSpace` part, whether the
    /// spec writes exactly `xml`; for a `c:chartSpace` part, whether the
    /// two parts read as the same chart (so a part that a source-preserving
    /// edit retouched still counts).
    #[must_use]
    pub fn is_authored(&self, xml: &[u8], limits: &Limits) -> bool {
        let Ok(limits) = limits.validate() else {
            return false;
        };
        if limits.validate_spec_for_chart(&self.spec).is_err() {
            return false;
        }
        let Ok(rebuilt) = self
            .spec
            .to_xml_with_policy(self.external_data.as_deref(), &limits)
        else {
            return false;
        };
        if rebuilt == xml {
            return true;
        }
        if self.spec.variant().kind.is_extended() {
            return false;
        }
        let normalized = |xml: &[u8]| -> Option<Vec<u8>> {
            let chart = crate::chart::reader::read(xml, &limits).ok()?;
            let mut out = Vec::new();
            crate::chart::writer::write_with_rels(
                &mut out,
                &chart,
                &limits,
                self.external_data.as_deref(),
                None,
            )
            .ok()?;
            Some(out)
        };
        normalized(xml).is_some_and(|original| normalized(&rebuilt) == Some(original))
    }
}

/// Read a chart part — `c:chartSpace`, or `cx:chartSpace` for an extended
/// family — back into the spec that writes it.
///
/// ```
/// use litchi_drawingml::chart::authoring::{self, Kind, Series, Spec, Variant};
/// use litchi_drawingml::color::Argb;
///
/// let spec = Spec::new(Variant::new(Kind::Bar))
///     .with_title("Sales")
///     .with_categories(["Q1", "Q2"])
///     .with_series(Series::new("East", vec![1.0, 2.0]).with_color(Argb::parse("4472C4")?));
/// let xml = spec.to_xml(None)?;
/// let parsed = authoring::read(&xml, &litchi_drawingml::chart::Limits::DEFAULT)?;
/// assert_eq!(parsed.spec.variant().kind, Kind::Bar);
/// assert_eq!(parsed.spec.series()[0].color, Some(Argb::parse("4472C4")?));
/// assert!(parsed.is_authored(&xml, &litchi_drawingml::chart::Limits::DEFAULT));
/// # Ok::<(), litchi_drawingml::Error>(())
/// ```
///
/// # Errors
///
/// Returns the chart reader's errors, and [`Error::Invalid`] for a chart
/// with no authoring form (a surface, bar-of-pie or region-map chart).
pub fn read(xml: &[u8], limits: &Limits) -> Result<Parsed> {
    if crate::chart::chartex::is_chartex(xml) {
        return crate::chart::chartex::read(xml, limits);
    }
    let chart = crate::chart::reader::read(xml, limits)?;
    let external_data = chart
        .external_data
        .as_ref()
        .and_then(|data| data.relationship_id.clone());
    let parsed = Parsed {
        spec: of_chart(&chart)?,
        external_data,
    };
    limits.validate_spec_for_chart(&parsed.spec)?;
    Ok(parsed)
}

fn title_text(title: Option<&TitleText>) -> Option<String> {
    match title? {
        TitleText::Literal(rich) => Some(rich.text.clone()),
        TitleText::Reference(reference) => Some(reference.formula.clone()),
    }
}

/// Read the first DrawingML line and RGB color of preserved chart properties.
/// Some chart fragments inherit their namespace bindings from the chart.
fn shape_style(properties: Option<&ShapeProperties>) -> (Option<Argb>, Option<f64>) {
    use litchi_ooxml_common::xml::namespace::NsReader;
    use quick_xml::{events::Event, name::ResolveResult};

    let Some(properties) = properties else {
        return (None, None);
    };
    let mut reader = NsReader::from_reader(properties.as_xml());
    let mut depth = 0;
    let mut color = None;
    let mut rgb_depth = None;
    let mut width = None;
    while let Ok((ns, event)) = reader.read_resolved_event() {
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                let drawing = match ns {
                    ResolveResult::Bound(uri) => {
                        uri.as_ref() == super::DRAWING_NS.as_bytes()
                            || uri.as_ref() == b"http://purl.oclc.org/ooxml/drawingml/main"
                    },
                    ResolveResult::Unknown(prefix) => prefix == b"a",
                    ResolveResult::Unbound => false,
                };
                let attr = |key| {
                    crate::lexical::attribute(tag, key, tag.decoder())
                        .ok()
                        .flatten()
                };
                if drawing {
                    match tag.local_name().as_ref() {
                        b"ln" if width.is_none() => {
                            width = attr(b"w")
                                .and_then(|s| crate::lexical::integer::<u32>(&s).ok())
                                .map(|w| f64::from(w) / 12_700.0);
                        },
                        b"srgbClr" if color.is_none() => {
                            color = attr(b"val")
                                .and_then(|s| Rgb::parse(&s).ok())
                                .map(Argb::opaque);
                            if matches!(event, Event::Start(_)) {
                                rgb_depth = Some(depth + 1);
                            }
                        },
                        b"alpha" if rgb_depth == Some(depth) => {
                            if let Some(rgb) = color
                                && let Some(alpha) = attr(b"val").and_then(|s| {
                                    crate::lexical::percentage_in(&s, 0, 100_000).ok()
                                })
                            {
                                color = Some(Argb::with_alpha(
                                    rgb.rgb(),
                                    ((alpha * 255 + 50_000) / 100_000) as u8,
                                ));
                            }
                        },
                        _ => {},
                    }
                }
                if matches!(event, Event::Start(_)) {
                    depth += 1;
                }
            },
            Event::End(_) => {
                if rgb_depth == Some(depth) {
                    rgb_depth = None;
                }
                depth -= 1;
            },
            Event::Eof => break,
            _ => {},
        }
    }
    (color, width)
}

pub(crate) fn shape_color(properties: Option<&ShapeProperties>) -> Option<Argb> {
    shape_style(properties).0
}

#[test]
fn chart_formatting_resolves_aliased_and_encoded_scalar_attributes() {
    let xml = br#"<c:spPr xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/main"><q:ln w=' +0127&#48;0 '><q:solidFill><q:srgbClr val='aabbcc'><q:alpha val='50.000&#48;%'/></q:srgbClr></q:solidFill></q:ln></c:spPr>"#;
    let properties = ShapeProperties::from_xml(xml.to_vec()).unwrap();
    let (color, width) = shape_style(Some(&properties));
    assert_eq!(
        color,
        Some(Argb::with_alpha(Rgb::parse("AABBCC").unwrap(), 128))
    );
    assert_eq!(width, Some(1.0));
}

fn binding(chart: &Chart) -> Binding {
    let first = chart
        .plot_area
        .type_groups
        .iter()
        .flat_map(|group| group.common().series.iter())
        .min_by_key(|series| series.index);
    first
        .and_then(|series| series.values.as_ref().or(series.y_values.as_ref()))
        .and_then(|data| data.source_ref.as_ref())
        .and_then(|reference| crate::chart::chartex::binding_of(&reference.formula, 0))
        .unwrap_or(Binding::Literal)
}

impl Spec {
    /// The authoring spec of a typed chart (see [`read`]), with its binding
    /// inferred from the first series' references.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Invalid`] for a chart with no authoring form.
    pub fn of(chart: &Chart) -> Result<Self> {
        of_chart(chart)
    }
}

/// The authoring spec of a typed chart.
fn of_chart(chart: &Chart) -> Result<Spec> {
    let variant = Variant::of(chart)
        .ok_or_else(|| Error::Invalid("the chart family has no authoring form".into()))?;
    let mut spec = Spec::new(variant).with_legend(chart.legend.as_ref().map(|l| l.position));
    if let Some(title) = title_text(chart.title.as_ref()) {
        spec = spec.with_title(title);
    }
    let mut appearance = Appearance::default();
    if chart.auto_title_deleted != spec.title.is_none() {
        appearance.auto_title_deleted = Some(chart.auto_title_deleted);
    }
    if chart.legend.as_ref().is_some_and(|legend| legend.overlay) {
        appearance.legend_overlay = Some(true);
    }
    // Every series with its family, in index order.
    let mut series_list = Vec::new();
    for group in &chart.plot_area.type_groups {
        let family = match group {
            TypeGroup::Line(_) | TypeGroup::Line3D(_) => Kind::Line,
            TypeGroup::Area(_) | TypeGroup::Area3D(_) => Kind::Area,
            _ => Kind::Column,
        };
        for series in &group.common().series {
            series_list.push((series, family));
        }
    }
    series_list.sort_by_key(|(series, _)| series.index);
    let xy = matches!(variant.kind, Kind::Scatter | Kind::Bubble);
    if let Some((first, _)) = series_list.first() {
        let categories = match (&first.categories, &first.x_values) {
            (Some(categories), _) => categories.values.clone(),
            (None, Some(x)) if xy => x.values.iter().map(f64::to_string).collect(),
            _ => Vec::new(),
        };
        spec.categories = categories;
    }
    let single_pie = matches!(variant.kind, Kind::Pie | Kind::Doughnut) && series_list.len() == 1;
    for (series, _) in &series_list {
        let values = series
            .values
            .as_ref()
            .or(series.y_values.as_ref())
            .map(|data| data.values.clone())
            .unwrap_or_default();
        let mut built = Series::new(
            title_text(series.title.as_ref()).unwrap_or_default(),
            values,
        );
        let (color, width) = shape_style(series.shape_properties.as_ref());
        if let Some(color) = color {
            built = built.with_color(color);
        }
        if single_pie && !series.data_points.is_empty() {
            appearance.colors = series
                .data_points
                .iter()
                .filter_map(|point| shape_color(point.shape_properties.as_ref()))
                .collect();
        }
        if series.smooth {
            appearance.smooth = Some(true);
        }
        if series.explosion.is_some() {
            appearance.explosion = series.explosion;
        }
        if series.marker_present {
            appearance.marker = series.marker_symbol;
            appearance.marker_size = series.marker_size;
            appearance.marker_color =
                shape_color(series.marker_shape_properties.as_ref()).map(Argb::rgb);
        }
        if let Some(width) = width
            && (width - 2.25).abs() > f64::EPSILON
        {
            appearance.line_width = Some(width);
        }
        spec.series.push(built);
    }
    if variant.kind == Kind::Combo {
        spec.series_kinds = series_list.iter().map(|(_, family)| *family).collect();
    }
    if let Some(group) = chart.plot_area.type_groups.first() {
        let common = group.common();
        let default_vary = matches!(variant.kind, Kind::Pie | Kind::Doughnut);
        if common.vary_colors != default_vary {
            appearance.vary_colors = Some(common.vary_colors);
        }
        // The writer's default container shows nothing and is not deleted;
        // an authored `Labels` writes a deleted container when it shows
        // nothing.
        if let Some(labels) = common.data_labels.as_ref().filter(|labels| {
            labels.deleted
                || labels.show_value
                || labels.show_category_name
                || labels.show_series_name
                || labels.show_percent
        }) {
            appearance.labels = Some(Labels {
                value: labels.show_value,
                category: labels.show_category_name,
                series: labels.show_series_name,
                percent: labels.show_percent,
                position: labels.position,
            });
        }
        match group {
            TypeGroup::Bar(bar) => {
                if bar.gap_width != Some(150) {
                    appearance.gap_width = bar.gap_width;
                }
                let default_overlap = (variant.grouping != super::Grouping::Standard
                    && variant.kind != Kind::Combo)
                    .then_some(100);
                if bar.overlap != default_overlap {
                    appearance.overlap = bar.overlap;
                }
            },
            TypeGroup::Bar3D(bar) => {
                if bar.gap_width != Some(150) {
                    appearance.gap_width = bar.gap_width;
                }
            },
            TypeGroup::Line(line) if line.smooth => appearance.smooth = Some(true),
            TypeGroup::Pie(pie) if pie.first_slice_angle != 0 => {
                appearance.first_slice_angle = Some(pie.first_slice_angle);
            },
            TypeGroup::Doughnut(doughnut) => {
                if doughnut.first_slice_angle != 0 {
                    appearance.first_slice_angle = Some(doughnut.first_slice_angle);
                }
                if doughnut.hole_size != 50 {
                    appearance.hole_size = Some(doughnut.hole_size);
                }
            },
            TypeGroup::Scatter(scatter) if scatter.style != ScatterStyle::LineMarker => {
                appearance.scatter_style = Some(scatter.style);
            },
            TypeGroup::Radar(radar) if radar.style != RadarStyle::Marker => {
                appearance.radar_style = Some(radar.style);
            },
            _ => {},
        }
    }
    let mut value_axes = 0;
    for axis in &chart.plot_area.axes {
        match axis {
            Axis::Category(axis) => {
                if let Some(title) = title_text(axis.common.title.as_ref()) {
                    spec.category_axis_title = Some(title);
                }
            },
            Axis::Value(axis) => {
                value_axes += 1;
                // A scatter chart's first value axis is its horizontal one.
                if xy && value_axes == 1 {
                    if let Some(title) = title_text(axis.common.title.as_ref()) {
                        spec.category_axis_title = Some(title);
                    }
                    continue;
                }
                if let Some(title) = title_text(axis.common.title.as_ref()) {
                    spec.value_axis_title = Some(title);
                }
                appearance.axis_min = axis.min;
                appearance.axis_max = axis.max;
                appearance.major_unit = axis.major_unit;
                appearance.hide_gridlines = !axis.common.show_major_gridlines;
                if axis.common.show_minor_gridlines {
                    appearance.minor_gridlines = Some(None);
                }
            },
            Axis::Date(_) | Axis::Series(_) => {},
        }
    }
    if let Some(view) = &chart.view_3d {
        let default = if variant.kind == Kind::Pie {
            (Some(30), Some(0))
        } else {
            (Some(15), Some(20))
        };
        if !variant.three_d || (view.rot_x, view.rot_y) != default || view.perspective.is_some() {
            appearance.view_3d = Some((
                view.rot_x.unwrap_or(0),
                view.rot_y.unwrap_or(0),
                view.perspective,
            ));
        }
    }
    spec.appearance = appearance;
    spec.binding = binding(chart);
    Ok(spec)
}
