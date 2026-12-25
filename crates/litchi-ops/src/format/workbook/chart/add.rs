//! The admission of an `add chart`: its keys, its data and its place.

use litchi_drawingml::chart::authoring::Kind;

use super::anchor::{chart_anchor, chart_bounds};
use super::host::Host;
use super::ranges::{admit_data_range, admit_series_range, read_range, series_range};
use super::{
    Anchor, ChartSetter, ExpansionLedger, StageLedger, Table, error, int, scalar_text_bytes, text,
};
use crate::error::{Code, Error, Result};
use crate::format::chart::{self as shared, AddProps, ChartEdit};
use crate::props::Props;
use crate::registry::Operation;
use crate::transaction::SemanticLimits;

/// A chart ready to be placed on its worksheet.
pub(crate) struct NewChart {
    pub(crate) anchor: Anchor,
    pub(crate) name: String,
    pub(crate) xml: Vec<u8>,
}

/// Build the chart that `given` describes, with the values, categories and
/// number formats of the cells it names.
#[allow(clippy::too_many_lines, reason = "one arm per chart property")]
pub(crate) fn new_chart(
    host: &dyn Host,
    table: &Table,
    given: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<NewChart> {
    let format = host.format();
    super::check_text(given, format)?;
    let mut props = AddProps::default();
    let mut staged = StageLedger::new(limits.max_staged_bytes(), format);
    let mut expanded = ExpansionLedger::new(limits.max_expanded_targets(), format);
    expanded.add(1, "chart")?;
    let mut range = None;
    let mut name = None;
    let mut origin = [0_u32; 2];
    let mut span = [8_u32, 15];
    let mut placement = None;
    let mut assigned = shared::Assigned::default();
    // `series{N}.values` given as a cell range, on any sheet:
    // the series number and the range's absolute reference.
    let mut references = Vec::new();
    let mut edits = ChartEdit::default();
    let mut range_series: Vec<(usize, String, &'static str)> = Vec::new();
    let mut numbers: Vec<usize> = Vec::new();
    let mut named = Vec::new();
    for (key, value) in shared::defaults::type_first(given) {
        let (index, entry) = table
            .resolve(key.as_str())
            .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
        assigned.assign(index, entry.spec.name, key.as_str())?;
        let entry = shared::axis::input(&entry);
        let result = entry.prepare(Operation::Add, value, |setter, scalar| {
            match setter {
                ChartSetter::ChartType => {
                    let value = text(scalar).unwrap_or_default();
                    staged.add(value.len(), entry.spec.name)?;
                    props.variant = Some(shared::parse_variant(&value)?);
                },
                ChartSetter::Title => {
                    let value = text(scalar);
                    staged.add(value.as_ref().map_or(0, String::len), entry.spec.name)?;
                    props.title = value;
                },
                ChartSetter::Legend => {
                    let value = text(scalar).unwrap_or_default();
                    staged.add(value.len(), entry.spec.name)?;
                    props.legend = Some(shared::parse_legend(&value)?);
                },
                ChartSetter::Categories => {
                    let value = text(scalar).unwrap_or_default();
                    staged.add(value.len(), entry.spec.name)?;
                    props.categories = Some(shared::parse_list(&value, "categories")?);
                },
                ChartSetter::CatTitle => {
                    let value = text(scalar);
                    staged.add(value.as_ref().map_or(0, String::len), entry.spec.name)?;
                    props.category_axis_title = value;
                },
                ChartSetter::AxisTitle => {
                    let value = text(scalar);
                    staged.add(value.as_ref().map_or(0, String::len), entry.spec.name)?;
                    props.value_axis_title = value;
                },
                ChartSetter::Data => {
                    let value = text(scalar).unwrap_or_default();
                    staged.add(value.len(), entry.spec.name)?;
                    props.data = Some(shared::parse_data(&value)?);
                },
                ChartSetter::DataRange => {
                    let value = text(scalar);
                    staged.add(value.as_ref().map_or(0, String::len), entry.spec.name)?;
                    range = value;
                },
                ChartSetter::Name => {
                    let value = text(scalar).unwrap_or_default();
                    staged.add(value.len(), entry.spec.name)?;
                    if value.contains('\0') {
                        return Err(error(Code::InvalidValue, "the name contains NUL", format)
                            .with_property_wire("name"));
                    }
                    name = Some(value);
                },
                ChartSetter::Anchor => {
                    staged.add(scalar_text_bytes(scalar), "anchor")?;
                    placement = Some(chart_anchor(&text(scalar).unwrap_or_default(), format)?);
                },
                ChartSetter::X => origin[0] = int(scalar),
                ChartSetter::Y => origin[1] = int(scalar),
                ChartSetter::Width => span[0] = int(scalar),
                ChartSetter::Height => span[1] = int(scalar),
                ChartSetter::Format(key) => {
                    staged.add(scalar_text_bytes(scalar), entry.spec.name)?;
                    props.format(key, scalar)?;
                },
                ChartSetter::Numbered(number) => {
                    numbers.push(usize::from(number) + 1);
                    let value = text(scalar).unwrap_or_default();
                    staged.add(value.len(), entry.spec.name)?;
                    props.numbered_series(usize::from(number) + 1, &value)?;
                },
                ChartSetter::Dotted(number, field) => {
                    let number = usize::from(number) + 1;
                    let value = text(scalar).unwrap_or_default();
                    staged.add(value.len(), entry.spec.name)?;
                    if field != shared::SeriesField::Color {
                        numbers.push(number);
                    }
                    if field == shared::SeriesField::Name {
                        named.push(number);
                    }
                    if field == shared::SeriesField::Values && shared::is_range_reference(&value) {
                        range_series.push((number, value, entry.spec.name));
                    } else {
                        props.dotted_series(number, field, &value)?;
                    }
                },
            }
            Ok(())
        });
        result.map_err(|e| e.with_property_wire(key.as_str()))?;
    }
    if let Some([x, y, w, h]) = placement {
        origin = [x, y];
        span = [w, h];
    }
    if range.is_some() && props.data.is_some() {
        return Err(error(
            Code::InvalidArgument,
            "a chart takes data or dataRange, not both",
            format,
        )
        .with_property_wire("dataRange"));
    }
    // Admit the range shape and its minimum logical payload before any
    // worksheet cell is materialized.  The exact text and reference charge
    // is checked again while the cells are read below.
    for (_, range, key) in &range_series {
        admit_series_range(range, key, &mut expanded, &staged)?;
    }
    if let Some(range) = range.as_deref() {
        admit_data_range(range, &mut expanded, &staged)?;
    }
    for (number, range, key) in range_series {
        let cache = series_range(host, &range, key, &mut staged)?;
        let dense = shared::join_values(&cache.numbers(key)?);
        props.dotted_series(number, shared::SeriesField::Values, &dense)?;
        references.push((number, cache, key));
    }
    let binding = match range {
        Some(range) => Some(read_range(
            host,
            &range,
            &mut props,
            &mut staged,
            &mut edits,
        )?),
        None => None,
    };
    if !references.is_empty() {
        let kind = props.variant.map_or(Kind::Column, |variant| variant.kind);
        if binding.is_some()
            || !matches!(
                kind,
                Kind::Column
                    | Kind::Bar
                    | Kind::Line
                    | Kind::Area
                    | Kind::Pie
                    | Kind::Doughnut
                    | Kind::Radar
                    | Kind::Combo
            )
        {
            return Err(error(
                Code::UnsupportedCapability,
                "a series bound to a cell range is authored for category charts without dataRange",
                format,
            )
            .with_property_wire(references[0].2)
            .with_suggestion(
                "give the values inline (1,2,3), or bind a worksheet range with dataRange",
            ));
        }
    }
    numbers.sort_unstable();
    numbers.dedup();
    props.resolve_theme(|| host.has_theme())?;
    let (mut spec, axes, formatting) = props.into_chart().map_err(|e| table.named(e, given))?;
    for (number, cache, key) in references {
        let index = numbers.iter().position(|held| *held == number).unwrap_or(0);
        edits.source(index as u32, key, cache);
    }
    if let Some((binding, headers)) = binding {
        spec = spec.with_binding(binding).with_shared_x();
        for (index, (header, reference)) in headers.into_iter().enumerate() {
            // A name given with the command stays a literal.
            if !named.contains(&(index + 1))
                && let Some(reference) = reference
                && spec.series().get(index).is_some_and(|s| s.name == header)
            {
                spec = spec.with_series_name_reference(index, reference);
            }
        }
        spec.validate().map_err(|error| {
            Error::new(Code::InvalidValue, error.to_string()).with_property_wire("dataRange")
        })?;
    }
    let xml = spec
        .to_xml(None)
        .and_then(|xml| litchi_drawingml::chart::edit::apply_worksheet_axis_changes(xml, &axes))
        .map_err(|error| {
            Error::new(Code::InvalidValue, error.to_string()).with_property_wire("data")
        })?;
    let xml = if edits.sources.is_empty() {
        xml
    } else {
        edits
            .apply(xml, false)?
            .ok_or_else(|| {
                error(
                    Code::InvalidValue,
                    "worksheet chart references unchanged",
                    format,
                )
            })?
            .xml
    };
    let xml = match formatting {
        Some(change) => change
            .format
            .apply(&xml)
            .map_err(|e| shared::native(e, change.property()))?,
        None => xml,
    };
    let anchor = chart_bounds(
        [origin[0], origin[1], span[0], span[1]],
        placement.is_some(),
        format,
    )?;
    let name = match name.or_else(|| spec.title().map(str::to_owned)) {
        Some(name) => name,
        // Counting reads the sheet's drawing: only for an unnamed chart.
        None => format!("Chart {}", host.chart_count()? + 1),
    };
    Ok(NewChart { anchor, name, xml })
}
