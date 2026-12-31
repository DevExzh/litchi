//! The admission of a `set` on a chart, a series or an axis.

use std::mem::size_of;

use litchi_core::FileFormat;
use litchi_drawingml::chart::edit::SeriesFormat;

use super::anchor::{Geometry, chart_anchor};
use super::host::Host;
use super::ranges::{admit_series_range, series_range};
use super::{
    ChartSetter, ExpansionLedger, StageLedger, Table, check_text, error, int, plot,
    scalar_text_bytes, text,
};
use crate::error::{Code, Result};
use crate::format::chart::{self as shared, ChartEdit, Role};
use crate::props::Props;
use crate::registry::Operation;
use crate::transaction::SemanticLimits;
use crate::value::Scalar;

/// The node a chart `set` names.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum Target {
    Chart,
    Series,
    Axis,
}

/// How much of the chart part a change can touch.
pub(crate) enum Scope {
    /// The whole chart, and its place.
    Chart,
    /// Only the format of the series with this `c:idx`.
    Series(u32, Vec<SeriesFormat>),
    /// Only the format of axes.
    Axes,
}

/// An admitted `set`.
pub(crate) struct Change {
    pub(crate) edit: ChartEdit,
    pub(crate) geometry: Geometry,
    pub(crate) scope: Scope,
}

/// Admit `props` for a node of the chart in `part`; `child` is the position
/// of the series or axis.
#[allow(clippy::too_many_lines, reason = "one arm per chart property")]
pub(crate) fn change(
    host: &dyn Host,
    table: &Table,
    (target, child): (Target, usize),
    part: &plot::Part,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Change> {
    let format = host.format();
    check_text(props, format)?;
    // Read on demand: moving a chart does not need its contents.
    let summary = || part.get();
    let mut edit = ChartEdit::default();
    let mut staged = StageLedger::new(limits.max_staged_bytes(), format);
    let mut expanded = ExpansionLedger::new(limits.max_expanded_targets(), format);
    expanded.add(1, "chart")?;
    if target == Target::Axis {
        staged.add(size_of::<litchi_sheet::drawing::plot::Change>(), "axis")?;
    }
    if target == Target::Series {
        staged.add(size_of::<litchi_sheet::drawing::plot::Change>(), "series")?;
        for (_, value) in props.iter() {
            staged.add(
                value
                    .as_text()
                    .map_or_else(|| value.to_string().len(), str::len),
                "series",
            )?;
        }
    }
    let mut geometry = Geometry::default();
    let mut assigned = shared::Assigned::default();
    for (key, value) in shared::defaults::type_first(props) {
        match target {
            Target::Chart => {
                let (_, entry) = table
                    .resolve(key.as_str())
                    .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
                let name = entry.spec.name;
                let entry = shared::axis::input(&entry);
                let result = entry.prepare(Operation::Set, value, |setter, scalar| {
                    staged.add(scalar_text_bytes(scalar), name)?;
                    match setter {
                        ChartSetter::Title => edit.title = Some(text(scalar)),
                        ChartSetter::Legend => {
                            edit.legend =
                                Some(shared::parse_legend(&text(scalar).unwrap_or_default())?);
                        },
                        ChartSetter::Categories => {
                            edit.categories = Some(shared::parse_list(
                                &text(scalar).unwrap_or_default(),
                                "categories",
                            )?);
                        },
                        ChartSetter::CatTitle | ChartSetter::AxisTitle => {
                            let role = if matches!(setter, ChartSetter::CatTitle) {
                                Role::Category
                            } else {
                                Role::Value
                            };
                            let axis = summary()?.axis(role).ok_or_else(|| {
                                error(
                                    Code::UnsupportedProperty,
                                    "the chart has no such axis",
                                    format,
                                )
                                .with_property_wire(name)
                            })?;
                            edit.axis_title(axis, text(scalar))?;
                        },
                        ChartSetter::Numbered(n) => {
                            edit.numbered_set(summary()?, n, text(scalar).unwrap_or_default())?
                        },
                        ChartSetter::Dotted(number, field) => edit.dotted_series(
                            summary()?,
                            usize::from(number) + 1,
                            field,
                            text(scalar),
                        )?,
                        ChartSetter::ChartType => {
                            edit.chart_type(summary()?, &text(scalar).unwrap_or_default())?;
                        },
                        ChartSetter::Data => {
                            edit.data(summary()?, &text(scalar).unwrap_or_default())?;
                        },
                        ChartSetter::Format(key) => edit.format(summary()?, key, name, scalar)?,
                        ChartSetter::Anchor => {
                            geometry.range =
                                Some(chart_anchor(&text(scalar).unwrap_or_default(), format)?)
                        },
                        ChartSetter::X => geometry.cells[0] = Some(int(scalar)),
                        ChartSetter::Y => geometry.cells[1] = Some(int(scalar)),
                        ChartSetter::Width => geometry.cells[2] = Some(int(scalar)),
                        ChartSetter::Height => geometry.cells[3] = Some(int(scalar)),
                        ChartSetter::DataRange | ChartSetter::Name => {
                            unreachable!("chart set admission")
                        },
                    }
                    Ok(())
                });
                result.map_err(|e| e.with_property_wire(key.as_str()))?;
            },
            Target::Series => {
                let index = summary()?
                    .series
                    .get(child)
                    .map(|series| series.index)
                    .ok_or_else(|| error(Code::PathNotFound, "the series is missing", format))?;
                let name = key.as_str();
                let range_key = if name.eq_ignore_ascii_case("values") {
                    Some("values")
                } else if name.eq_ignore_ascii_case("categories") {
                    Some("categories")
                } else {
                    None
                };
                if let Some(key) = range_key
                    && let Some(range) = value.as_text()
                    && shared::is_range_reference(range)
                {
                    admit_series_range(range, key, &mut expanded, &staged)?;
                    let cache = series_range(host, range, key, &mut staged)?;
                    edit.source(index, key, cache);
                } else {
                    edit.set_series(Some(index), name, value)?;
                }
            },
            Target::Axis => {
                let axis = summary()?
                    .axes
                    .get(child)
                    .ok_or_else(|| error(Code::PathNotFound, "the axis is missing", format))?;
                let entry = shared::axis::resolve(key.as_str(), axis, &mut assigned)?;
                let name = entry.spec.name;
                entry
                    .prepare(Operation::Set, value, |setter, scalar| {
                        staged.add(
                            value
                                .as_text()
                                .map_or_else(|| value.to_string().len(), str::len),
                            name,
                        )?;
                        if format == FileFormat::Xlsb && matches!(name, "min" | "max") {
                            let bound = match scalar {
                                Some(Scalar::Number(bound)) => Some(bound),
                                _ => None,
                            };
                            edit.any_axis_bound(axis, name == "max", bound);
                            return Ok(());
                        }
                        edit.set_axis(axis, shared::axis::PROPS[setter].name, scalar)
                    })
                    .map_err(|e| e.with_property_wire(key.as_str()))?;
            },
        }
    }
    let axis_format = target == Target::Axis
        && !edit.axis_changes.is_empty()
        && edit.axis_ranges.is_empty()
        && edit.axis_titles.is_empty()
        && !summary()?.extended;
    // XLSB also checks a chart's `majorUnit` against the stored minor one.
    let single = format == FileFormat::Xlsb
        && target == Target::Chart
        && props.len() == 1
        && props
            .iter()
            .any(|(key, _)| key.as_str().eq_ignore_ascii_case("majorUnit"));
    if (target == Target::Axis || single) && !summary()?.extended {
        part.check_intervals(&edit.axis_changes)?;
    }
    let scope = match edit.worksheet_formats() {
        Some((index, formats)) => Scope::Series(index, formats),
        None if axis_format => Scope::Axes,
        None => Scope::Chart,
    };
    Ok(Change {
        edit,
        geometry,
        scope,
    })
}

/// Admit an `add series` under the chart in `part`.
pub(crate) fn new_series(
    host: &dyn Host,
    part: &plot::Part,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<ChartEdit> {
    let format = host.format();
    check_text(node.props(), format)?;
    let mut expanded = ExpansionLedger::new(limits.max_expanded_targets(), format);
    expanded.add(1, "series")?;
    let mut staged = StageLedger::new(limits.max_staged_bytes(), format);
    for (_, value) in node.props().iter() {
        staged.add(value.as_text().map_or(0, str::len), "series")?;
    }
    ChartEdit::append(
        part.get()?,
        node,
        Some(&mut |range, key| {
            admit_series_range(range, key, &mut expanded, &staged)?;
            series_range(host, range, key, &mut staged)
        }),
    )
}
