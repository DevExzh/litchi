//! Conversion of the parsed BIFF chart graph into DrawingML.

mod cache;

use crate::sheet::formula::SheetScope;
use crate::sheet::formula::{biff8, text};
use crate::sheet::model::{SheetKind, Value, Workbook};
use crate::{
    error::Result,
    report::{Category, ChartFeature, Location, Reason, Recorder},
};
use dst::{plot_area as plot, types as t};
use litchi_xls::chart as src;
use litchi_xlsx::authoring::{chart as dst, drawing as draw};
use std::collections::HashMap;

fn grouping(flags: u16, bar: bool) -> t::BarGrouping {
    if flags & 2 != 0 {
        t::BarGrouping::PercentStacked
    } else if flags & 1 != 0 {
        t::BarGrouping::Stacked
    } else if bar {
        t::BarGrouping::Clustered
    } else {
        t::BarGrouping::Standard
    }
}

fn group(g: &src::Group, stock: bool) -> dst::TypeGroup {
    use dst::TypeGroup as T;
    let mut kind = match &g.kind {
        src::GroupKind::Bar {
            flags,
            gap,
            overlap,
        } => {
            let direction = if flags & 1 != 0 {
                t::BarDirection::Bar
            } else {
                t::BarDirection::Column
            };
            let mut v = plot::BarTypeGroup::new(direction, grouping(flags >> 1, true));
            v.gap_width = Some((*gap).into());
            v.overlap = Some((*overlap).into());
            T::Bar(v)
        },
        src::GroupKind::Line { .. } if stock => T::Stock(plot::StockTypeGroup::new()),
        src::GroupKind::Line { flags } => {
            T::Line(plot::LineTypeGroup::new(grouping(*flags, false)))
        },
        src::GroupKind::Area { flags } => {
            T::Area(plot::AreaTypeGroup::new(grouping(*flags, false)))
        },
        src::GroupKind::Pie {
            hole_size,
            rotation,
            ..
        } if *hole_size > 0 => {
            let mut v = plot::DoughnutTypeGroup::new();
            v.hole_size = u32::from(*hole_size);
            v.first_slice_angle = u32::from(*rotation);
            T::Doughnut(v)
        },
        src::GroupKind::Pie { rotation, .. } => {
            let mut v = plot::PieTypeGroup::new();
            v.first_slice_angle = (*rotation).into();
            T::Pie(v)
        },
        src::GroupKind::Scatter { flags, .. } if flags & 1 != 0 => {
            T::Bubble(plot::BubbleTypeGroup::new())
        },
        src::GroupKind::Scatter { .. } => {
            T::Scatter(plot::ScatterTypeGroup::new(t::ScatterStyle::Marker))
        },
        src::GroupKind::Radar { filled, .. } => T::Radar(plot::RadarTypeGroup::new(if *filled {
            t::RadarStyle::Filled
        } else {
            t::RadarStyle::Standard
        })),
        src::GroupKind::Surface { flags } => {
            let mut v = plot::SurfaceTypeGroup::new();
            v.wireframe = flags & 1 == 0;
            T::Surface(v)
        },
        src::GroupKind::OfPie { options } => {
            let mut v = plot::OfPieTypeGroup::new(if options.payload()[0] == 2 {
                t::OfPieType::Bar
            } else {
                t::OfPieType::Pie
            });
            v.gap_width = Some(options.gap().into());
            v.second_pie_size = Some(options.secondary_size().into());
            T::OfPie(v)
        },
    };
    kind.common_mut().vary_colors = g.vary_colors;
    kind
}

fn reference(
    series: &src::Series,
    role: src::Role,
    context: &impl biff8::DecodeContext,
    lost: &mut bool,
) -> Option<dst::data::DataSourceRef> {
    let link = series.link(role)?;
    if link.source != src::Source::Cells {
        return None;
    }
    match biff8::decode(&link.formula_tokens, &[], (0, 0), context) {
        Ok(expr) => Some(dst::data::DataSourceRef::new(text::print(&expr))),
        Err(_) => {
            *lost = true;
            None
        },
    }
}

struct Cache {
    source_ref: Option<dst::data::DataSourceRef>,
    points: Vec<src::Cache>,
}

impl Cache {
    fn numbers(
        self,
        tag: &'static str,
        count: u16,
        cache: &mut cache::Series,
        lost: &mut bool,
    ) -> dst::NumericData {
        let mut values = Vec::with_capacity(self.points.len());
        let mut indexes = Vec::with_capacity(self.points.len());
        for p in self.points {
            match p.value {
                src::Value::Number(value) => {
                    indexes.push(p.point);
                    values.push(value)
                },
                src::Value::Blank => {},
                _ => *lost = true,
            }
        }
        cache.field(tag, count, indexes, false);
        dst::NumericData {
            source_ref: self.source_ref,
            values,
            format_code: None,
        }
    }
    fn labels(self, count: u16, numeric: bool, cache: &mut cache::Series) -> dst::StringData {
        let mut values = Vec::with_capacity(self.points.len());
        let mut indexes = Vec::with_capacity(self.points.len());
        for p in self.points {
            let value = match p.value {
                src::Value::Text(s) => s,
                src::Value::Number(n) => n.to_string(),
                src::Value::Blank => continue,
            };
            values.push(value);
            indexes.push(p.point);
        }
        cache.field("cat", count, indexes, numeric);
        dst::StringData {
            source_ref: self.source_ref,
            values,
        }
    }
}

fn scale_value(value: f64, log: bool, lost: &mut bool) -> Option<f64> {
    if !log {
        return Some(value);
    }
    let v = 10f64.powf(value);
    if v.is_finite() && v > 0.0 {
        Some(v)
    } else {
        *lost = true;
        None
    }
}

fn axes(
    chart: &mut dst::Chart,
    axes: &[src::Axis],
    details: &src::ChartDetails,
    horizontal: bool,
    scatter: bool,
    lost: &mut bool,
) {
    let roles = [
        src::AxisKind::CategoryOrHorizontal,
        src::AxisKind::ValueOrVertical,
    ];
    let sources = roles.map(|role| axes.iter().position(|a| a.kind == role));
    for index in 0..2 {
        let axis = sources[index].map(|i| &axes[i]);
        let other = sources[1 - index];
        let category_range = sources[index].and_then(|i| details.category_ranges.get(&i));
        let other_range = other.and_then(|i| details.category_ranges.get(&i));
        let id = index as u32 + 1;
        let pos = if (index == 0) ^ horizontal {
            t::AxisPosition::Bottom
        } else {
            t::AxisPosition::Left
        };
        let mut out = if index == 0 && !scatter {
            let mut cat = dst::CategoryAxis::new(id, pos, 3 - id);
            if let Some(r) = category_range {
                if r.reversed {
                    cat.common.orientation = t::AxisOrientation::MaxMin;
                }
                cat.tick_label_skip = (1..=31999)
                    .contains(&r.label_interval)
                    .then_some(u32::from(r.label_interval));
                cat.tick_mark_skip = (1..=31999)
                    .contains(&r.tick_interval)
                    .then_some(u32::from(r.tick_interval));
            }
            dst::Axis::Category(cat)
        } else {
            let mut val = dst::ValueAxis::new(id, pos, 3 - id);
            if let Some(s) = axis.and_then(|a| a.scale.as_ref()) {
                let log = s.flags & 0x20 != 0;
                val.log_base = log.then_some(10.0);
                if s.flags & 1 == 0 {
                    val.min = scale_value(s.minimum, log, lost);
                }
                if s.flags & 2 == 0 {
                    val.max = scale_value(s.maximum, log, lost);
                }
                val.major_unit = (s.flags & 4 == 0 && s.major > 0.0).then_some(s.major);
                val.minor_unit = (s.flags & 8 == 0 && s.minor > 0.0).then_some(s.minor);
                if s.flags & 0x40 != 0 {
                    val.common.orientation = t::AxisOrientation::MaxMin;
                }
            }
            if let Some(r) = other_range {
                val.cross_between = if r.between {
                    dst::axis::AxisCrossBetween::Between
                } else {
                    dst::axis::AxisCrossBetween::MidCategory
                };
            }
            dst::Axis::Value(val)
        };
        // BIFF attaches the crossing coordinate to the scale that supplies
        // its units. DrawingML places it on the axis that crosses that scale.
        let common = out.common_mut();
        if let Some(s) = other.and_then(|i| axes[i].scale.as_ref()) {
            if s.flags & 0x80 != 0 {
                common.cross_mode = dst::axis::AxisCrossMode::Max;
            } else if s.flags & 0x10 == 0 {
                common.crosses_at = scale_value(s.crossing, s.flags & 0x20 != 0, lost);
            }
        } else if let Some(r) = other_range {
            if r.maximum {
                common.cross_mode = dst::axis::AxisCrossMode::Max;
            } else if (1..=31999).contains(&r.crossing) {
                common.crosses_at = Some(f64::from(r.crossing));
            } else {
                *lost = true;
            }
        }
        if let Some(a) = axis {
            common.show_major_gridlines = a
                .lines
                .iter()
                .any(|l| l.kind == src::AxisLineKind::MajorGridlines);
            common.show_minor_gridlines = a
                .lines
                .iter()
                .any(|l| l.kind == src::AxisLineKind::MinorGridlines);
            *lost |= a.tick.is_some() || !a.lines.is_empty();
        }
        chart.plot_area.axes.push(out);
    }
    *lost |= axes.len() > 2;
}

// Embedded charts often omit the cached SIIndex sections because their
// ranges live in the host workbook. Use the already admitted cell values.
fn local_cache(
    link: Option<&src::DataLink>,
    context: &impl biff8::DecodeContext,
    book: &Workbook,
    kind: src::CacheKind,
    budget: &mut usize,
) -> Vec<src::Cache> {
    let Some(reference) = link.and_then(|l| {
        if let [r] = l.references.as_slice() {
            Some(r)
        } else {
            None
        }
    }) else {
        return Vec::new();
    };
    let Some(SheetScope::Sheet(name)) = context.scope(reference.extern_sheet_index) else {
        return Vec::new();
    };
    let Some(sheet) = book.sheets.iter().find(|s| s.name == name) else {
        return Vec::new();
    };
    let (r0, r1) = (
        u32::from(reference.first_row),
        u32::from(reference.last_row),
    );
    let (c0, c1) = (
        u32::from(reference.first_column),
        u32::from(reference.last_column),
    );
    let start = sheet
        .cells
        .partition_point(|c| (c.row, c.column) < (r0, c0));
    let mut points = Vec::new();
    for cell in sheet.cells[start..]
        .iter()
        .take_while(|c| (c.row, c.column) <= (r1, c1))
    {
        if !(c0..=c1).contains(&cell.column) {
            continue;
        }
        let Some(point) = ((cell.row - r0) * (c1 - c0 + 1) + cell.column - c0)
            .try_into()
            .ok()
        else {
            break;
        };
        let value = match &cell.value {
            Value::Number(n) => src::Value::Number(*n),
            Value::Text(n) => {
                if let Some(t) = book.strings.get(*n as usize) {
                    src::Value::Text(t.text.clone())
                } else {
                    continue;
                }
            },
            _ => continue,
        };
        if *budget == 0 {
            break;
        }
        *budget -= 1;
        points.push(src::Cache {
            point,
            series: 0,
            kind,
            format: 0,
            value,
        });
    }
    points
}

fn encode(
    entry: src::Entry,
    details: src::ChartDetails,
    context: &impl biff8::DecodeContext,
    book: &Workbook,
) -> Option<(Vec<u8>, bool)> {
    let source = entry.chart;
    let mut chart = dst::Chart::new();
    chart.date_1904 = book.date1904;
    let stock = source.kind() == src::Kind::Stock;
    let mut lost = false;
    if let Some(title) = source.title {
        chart = chart.with_title(title);
    }
    if let Some(legend) = source.legend {
        chart.legend = Some(dst::Legend::new(
            match details
                .legend_layout
                .as_ref()
                .map_or(legend.position, |v| v.auto_layout_type())
            {
                0 => t::LegendPosition::Bottom,
                1 => t::LegendPosition::TopRight,
                2 => t::LegendPosition::Top,
                3 => t::LegendPosition::Right,
                4 => t::LegendPosition::Left,
                _ => t::LegendPosition::Right,
            },
        ));
        lost |= legend.flags & 1 == 0;
    }
    let mut caches: HashMap<(usize, src::CacheKind), Vec<src::Cache>> = HashMap::new();
    for cache in source.cached_values {
        caches
            .entry((cache.series.into(), cache.kind))
            .or_default()
            .push(cache);
    }
    for v in caches.values_mut() {
        v.sort_by_key(|p| p.point);
    }
    let mut series_caches = Vec::new();
    let mut cache_budget = src::Limits::default().max_cached_values;
    let view = source
        .unknown_records
        .iter()
        .find(|r| r.record_type == 0x103a)
        .and_then(|r| litchi_xls::Chart3d::parse(&r.data).ok());
    if let Some(v) = &view {
        let mut d = dst::View3D::new();
        d.rot_y = u32::try_from(v.rotation()).ok();
        d.set_elevation(v.elevation()).ok()?;
        d.right_angle_axes = !v.perspective();
        d.depth_percent = u32::try_from(v.depth())
            .ok()
            .filter(|n| (20..=2000).contains(n));
        d.height_percent = Some(u32::from(v.height())).filter(|n| (5..=500).contains(n));
        chart.view_3d = Some(d);
    }
    let mut series_axis = false;
    let mut any_axes = false;
    let mut horizontal = false;
    let mut scatter_axes = false;
    for source_group in &source.groups {
        let mut g = group(source_group, stock);
        if let Some(view) = &view {
            g = match g {
                dst::TypeGroup::Bar(v) => {
                    let grouping = if !view.cluster() && v.grouping == t::BarGrouping::Clustered {
                        t::BarGrouping::Standard
                    } else {
                        v.grouping
                    };
                    let mut d = plot::Bar3DTypeGroup::new(v.direction, grouping);
                    d.gap_width = v.gap_width;
                    dst::TypeGroup::Bar3D(d)
                },
                dst::TypeGroup::Line(v) => {
                    dst::TypeGroup::Line3D(plot::Line3DTypeGroup::new(v.grouping))
                },
                dst::TypeGroup::Area(v) => {
                    dst::TypeGroup::Area3D(plot::Area3DTypeGroup::new(v.grouping))
                },
                dst::TypeGroup::Pie(_) => dst::TypeGroup::Pie3D(plot::Pie3DTypeGroup::new()),
                dst::TypeGroup::Surface(v) if !view.walls_2d() => {
                    let mut d = plot::Surface3DTypeGroup::new();
                    d.wireframe = v.wireframe;
                    dst::TypeGroup::Surface3D(d)
                },
                v => v,
            };
            g.common_mut().vary_colors = source_group.vary_colors;
        }
        let scatter = matches!(g, dst::TypeGroup::Scatter(_) | dst::TypeGroup::Bubble(_));
        let bubble = matches!(g, dst::TypeGroup::Bubble(_));
        lost |= !source_group.lines.is_empty()
            || !source_group.drop_bars.is_empty()
            || matches!(
                source_group.kind,
                src::GroupKind::OfPie { .. }
                    | src::GroupKind::Scatter { .. }
                    | src::GroupKind::Surface { .. }
            );
        if !matches!(
            g,
            dst::TypeGroup::Pie(_)
                | dst::TypeGroup::Pie3D(_)
                | dst::TypeGroup::OfPie(_)
                | dst::TypeGroup::Doughnut(_)
        ) {
            let depth_axis = matches!(
                g,
                dst::TypeGroup::Surface(_)
                    | dst::TypeGroup::Surface3D(_)
                    | dst::TypeGroup::Line3D(_)
                    | dst::TypeGroup::Area3D(_)
            );
            let depth_axis = depth_axis
                || matches!(&g,dst::TypeGroup::Bar3D(v) if v.grouping==t::BarGrouping::Standard);
            series_axis |= depth_axis;
            g.common_mut().axis_ids = if depth_axis {
                vec![1, 2, 3]
            } else {
                vec![1, 2]
            };
            any_axes = true;
            scatter_axes |= scatter;
            horizontal |= matches!(&g,dst::TypeGroup::Bar(v) if v.direction==t::BarDirection::Bar)
                || matches!(&g,dst::TypeGroup::Bar3D(v) if v.direction==t::BarDirection::Bar);
        }
        for (i, series) in source
            .series
            .iter()
            .enumerate()
            .filter(|(_, s)| s.chart_group == source_group.order)
        {
            let mut s = dst::Series::new(u32::try_from(i).ok()?);
            s.title = reference(series, src::Role::Name, context, &mut lost)
                .map(dst::TitleText::Reference)
                .or_else(|| series.name.as_ref().map(dst::TitleText::from_string));
            let mut data = |kind, role| Cache {
                source_ref: reference(series, role, context, &mut lost),
                points: caches.remove(&(i, kind)).unwrap_or_else(|| {
                    local_cache(series.link(role), context, book, kind, &mut cache_budget)
                }),
            };
            let categories = data(src::CacheKind::Categories, src::Role::Categories);
            let values = data(src::CacheKind::Values, src::Role::Values);
            let bubbles = bubble.then(|| data(src::CacheKind::Bubbles, src::Role::Bubbles));
            // Auxiliary trendline and error-bar SERIES have no value source.
            // Publishing them as ordinary series would produce an empty CT_NumDataSource.
            if values.source_ref.is_none() && values.points.is_empty() {
                lost = true;
                continue;
            }
            let has_categories = categories.source_ref.is_some() || !categories.points.is_empty();
            let mut cache = cache::Series::default();
            if matches!(s.title, Some(dst::TitleText::Reference(_))) {
                cache.name = series.name.clone();
            }
            let mut values = values.numbers(
                if scatter { "yVal" } else { "val" },
                series.value_count,
                &mut cache,
                &mut lost,
            );
            if let Some(link) = series.link(src::Role::Values) {
                values.format_code = book.styles.number_format_code(link.number_format);
            }
            if scatter {
                s.x_values = has_categories.then(|| {
                    categories.numbers("xVal", series.category_count, &mut cache, &mut lost)
                });
                s.y_values = Some(values);
            } else {
                s.categories = has_categories.then(|| {
                    categories.labels(
                        series.category_count,
                        series.category_kind == src::DataKind::Numeric,
                        &mut cache,
                    )
                });
                s.values = Some(values);
            }
            if let Some(b) = bubbles {
                s.bubble_sizes =
                    Some(b.numbers("bubbleSize", series.bubble_count, &mut cache, &mut lost));
            }
            g.common_mut().series.push(s);
            series_caches.push(cache);
        }
        chart.plot_area.type_groups.push(g);
    }
    if chart.plot_area.type_groups.is_empty() {
        return None;
    }
    if any_axes {
        axes(
            &mut chart,
            &source.axes,
            &details,
            horizontal,
            scatter_axes,
            &mut lost,
        );
    }
    if series_axis {
        chart
            .plot_area
            .axes
            .push(dst::Axis::Series(dst::SeriesAxis::new(
                3,
                t::AxisPosition::Bottom,
                2,
            )));
    }
    for (axis, title) in chart.plot_area.axes.iter_mut().zip(details.axis_titles) {
        axis.common_mut().title = title.map(dst::TitleText::from_string);
    }
    let mut bytes = Vec::new();
    dst::writer::write(&mut bytes, &chart, &dst::Limits::DEFAULT).ok()?;
    Some((cache::finish(bytes, &series_caches)?, lost))
}

pub(super) fn read(
    source: &litchi_xls::Package,
    index: usize,
    book: &Workbook,
    anchors: &[litchi_xls::sheet_features::ChartAnchor],
    binary: bool,
    context: &impl biff8::DecodeContext,
    rec: &mut Recorder<'_>,
) -> Result<Vec<(usize, draw::Drawing)>> {
    let sheet = &book.sheets[index];
    let mut drawings = Vec::new();
    let loc = Location::Sheet { sheet: index };
    let Ok(entries) = source.sheet_charts_with_details(index) else {
        rec.dropped(Category::Charts, loc, Reason::UnreadableSource)?;
        return Ok(drawings);
    };
    if entries.is_empty() {
        rec.dropped(Category::Charts, loc, Reason::UnreadableSource)?;
    }
    for (ordinal, (entry, details)) in entries.into_iter().enumerate() {
        let loc = Location::SheetObject {
            sheet: index,
            index: ordinal,
        };
        let omissions = [
            (!entry.chart.formatting.is_empty(), ChartFeature::Formatting),
            (!entry.chart.data_labels.is_empty(), ChartFeature::Labels),
            (details.unmapped_records > 0, ChartFeature::Records),
        ];
        if binary && let src::Location::Embedded { object_id, .. } = entry.location {
            // Several OfficeArt frames with the same Obj id would make
            // the source position of the authored chart ambiguous.
            if anchors.iter().filter(|a| a.object_id == object_id).count() > 1 {
                rec.dropped(Category::Charts, loc, Reason::UnreadableSource)?;
                continue;
            }
        }
        let width = i64::from(entry.chart.width) * 12700 / 65536;
        let height = i64::from(entry.chart.height) * 12700 / 65536;
        let absolute = draw::Anchor::Absolute {
            width: width.max(1),
            height: height.max(1),
        };
        let host = match entry.location {
            src::Location::Embedded { object_id, .. } => {
                anchors.iter().find(|a| a.object_id == object_id)
            },
            src::Location::ChartSheet { .. } => None,
        };
        let placement = if let Some(anchor) = host.and_then(|h| h.anchor) {
            super::drawings::anchor(
                sheet,
                (anchor.top_left(), anchor.bottom_right(), anchor.behavior()),
                super::drawings::digit_width(&book.styles),
            )
        } else {
            if matches!(entry.location, src::Location::Embedded { .. }) {
                rec.degraded(Category::Charts, loc, Reason::Approximated)?;
            }
            absolute
        };
        let order = host.map_or(usize::MAX, |h| h.order);
        let name = host
            .and_then(|h| h.name.clone())
            .or_else(|| entry.chart.title.clone())
            .unwrap_or_else(|| format!("Chart {}", drawings.len() + 1));
        let Some((xml, lost)) = encode(entry, details, context, book) else {
            rec.dropped(Category::Charts, loc, Reason::NotYetSupported)?;
            continue;
        };
        // A binary worksheet may retain different row heights and font
        // metrics. Keep a layout finding even for a complete chart graph.
        if binary && !lost && omissions.iter().all(|(omitted, _)| !omitted) {
            rec.degraded(Category::Charts, loc, Reason::Approximated)?;
        }
        for (omitted, feature) in omissions
            .into_iter()
            .chain([(lost, ChartFeature::DataOrLayout)])
        {
            if omitted {
                rec.degraded(Category::Charts, loc, Reason::ChartFeature { feature })?;
            }
        }
        rec.converted(Category::Charts, 1);
        drawings.push((
            order,
            draw::Drawing::new(placement, name, draw::Object::Chart(xml.into())),
        ));
    }
    if !binary && sheet.kind == SheetKind::Chart && !drawings.is_empty() {
        rec.converted(Category::SheetKinds, 1);
    }
    Ok(drawings)
}
