//! ChartEx, point and layout replay for worksheet charts with inline data.
use super::{
    Book, CHART_WRITE_TABLE, Item, Node, Result, SemanticLimits, anchor_cells, chart_value_at,
    new_chart,
};
use crate::format::chart::{self, FormatKey, Summary, defaults::Notices, formatting::Field};
use crate::format::xlsx::node::SheetHandle;
use crate::node::Value;
use crate::{Key, Props};
use litchi_xlsx::builder::chart::Anchor;

impl Node<'_> {
    /// The count includes charts the visitor could not reproduce.
    pub(crate) fn dump_charts(
        &self,
        spent: &mut usize,
        ordinary: &mut usize,
        emit: &mut dyn FnMut(usize, Props<'static>),
    ) -> Result<usize> {
        let Item::Sheet(sheet) = self.item() else {
            return Ok(0);
        };
        let limits = SemanticLimits::default();
        let host = Book::new(self.file(), sheet.position, &limits);
        let mut visit = |position, name, anchor, xml: &[u8]| {
            if let Some(props) = rebuild(&host, &limits, name, anchor, xml) {
                emit(position, props);
            }
        };
        Ok(match &sheet.handle {
            SheetHandle::Source { sheet } => {
                sheet.visit_layouts_for_dump(spent, ordinary, &mut visit)?
            },
            SheetHandle::Eager { sheet, .. } => {
                sheet.visit_layouts_for_dump(spent, ordinary, &mut visit)?
            },
        })
    }
}

fn rebuild(
    host: &Book<'_>,
    limits: &SemanticLimits,
    name: String,
    anchor: Anchor,
    xml: &[u8],
) -> Option<Props<'static>> {
    // Look for a supported override before parsing the chart.
    let points = memchr::memmem::find(xml, b"<c:dPt>").is_some();
    let symbols = memchr::memmem::find(xml, b"<c:symbol ").is_some();
    if !points && !symbols && memchr::memmem::find(xml, b"<c:manualLayout>").is_none() {
        memchr::memmem::find(xml, b"{4C495443-4849-4000-8000-")?;
    }
    let summary = Summary::read(xml).ok()?;
    let spec = summary.spec()?;
    if spec.series().len() > chart::NUMBERED_SERIES.len() {
        return None;
    }
    let mut props = Props::new().with(Key::wire("name"), name);
    let rule = summary.dump_rule(&mut props);
    let mut separate_alpha = false;
    if !summary.extended {
        if spec.secondary_axis_ids().is_some() {
            let mut secondary = Vec::new();
            for (i, series) in summary.series.iter().enumerate() {
                if let Some(Value::Bool(true)) = summary.series_value(i, "secondaryAxis") {
                    secondary.push((series.index.checked_add(1)?).to_string());
                }
            }
            props.push(Key::wire("secondaryAxis"), secondary.join(","));
        }
        // An eight-bit color alone cannot reproduce every alpha in thousandths
        // of a percent. The chart-level transparency must apply to all series.
        if let Some(Value::Int(alpha)) = summary.series_value(0, "alpha")
            && (1..summary.series.len())
                .all(|i| summary.series_value(i, "alpha") == Some(Value::Int(alpha)))
        {
            separate_alpha = true;
            props.push(
                Key::wire("transparency"),
                (100. - alpha as f64 / 1000.).to_string(),
            );
        }
    }
    // A sparse set of slice fills is not a palette starting at slice one.
    let separate_fill =
        points && (summary.dump_point_style(&mut props) || summary.individual_slices(xml));
    let cells = Some(anchor_cells(&anchor));
    for (i, key) in CHART_WRITE_TABLE.props.iter().enumerate() {
        if key.access.get
            && !(rule && key.name.starts_with("point") && key.name.ends_with(".color"))
            && key.access.add
            && !(key.name == "markerSize" && symbols && summary.automatic_size())
            && (summary.extended
                || classic(
                    CHART_WRITE_TABLE.format_key(i),
                    separate_alpha || separate_fill,
                    points || symbols,
                ))
            && let Some(v) = chart_value_at(&summary, cells, i)
        {
            props.push(Key::wire(key.name), v.to_string());
        }
    }
    if let Some(title) = spec.value_axis_title() {
        props.push(Key::wire("axisTitle"), title.to_owned());
    }
    let partial = points && !separate_fill && spec.series().iter().any(|s| s.color.is_none());
    for (i, series) in spec.series().iter().enumerate() {
        if partial
            && !separate_alpha
            && let Some(color) = series.color
        {
            props.push(
                Key::wire(chart::dotted_key(i + 1, chart::SeriesField::Color)),
                color.to_string(),
            );
        }
        if separate_alpha && let Some(color) = series.color {
            // A color with an alpha channel also changes the outline on radar charts.
            props.push(
                Key::wire(chart::dotted_key(i + 1, chart::SeriesField::Color)),
                color.rgb().to_string(),
            );
        }
        props.push(
            Key::wire(chart::dotted_key(i + 1, chart::SeriesField::Name)),
            series.name.clone(),
        );
        props.push(
            Key::wire(chart::dotted_key(i + 1, chart::SeriesField::Values)),
            chart::join_values(&series.values),
        );
    }
    if points {
        summary.finish_point_dump(xml, &mut props);
    }
    // Never replay stale cell caches as literals or discard unknown elements.
    let notices = Notices::begin();
    let built = new_chart(host, &CHART_WRITE_TABLE, &props, limits).ok()?;
    (chart::layout::replays(spec.variant().kind, xml, &built.xml)
        && built.anchor == anchor
        && !notices.ignored())
    .then_some(props)
}

// Use the individual coordinates so the shorthand does not assign the plot twice.
// Leave implicit formatting defaults to the author. The byte comparison checks
// that the command carries everything this chart needs.
fn classic(key: Option<FormatKey>, skip_palette: bool, details: bool) -> bool {
    use FormatKey as K;
    match key {
        Some(K::Colors) => !skip_palette,
        Some(K::Detail(_) | K::MarkerSize | K::Series(0) | K::VaryColors) => details,
        None | Some(K::ReferenceLine | K::ComboTypes | K::RadarStyle | K::LegendOverlay) => true,
        Some(K::Formatting(Field::PlotLayout | Field::TitleLayout | Field::LegendLayout)) => false,
        Some(K::Formatting(
            Field::TitleBold
            | Field::TitleColor
            | Field::TitleSize
            | Field::TitleFont
            | Field::TitleOverlay,
        )) => true,
        Some(other) => other.is_layout(),
    }
}
