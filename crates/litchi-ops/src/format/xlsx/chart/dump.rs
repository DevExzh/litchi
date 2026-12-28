//! ChartEx and manual layout replay for worksheet charts with inline data.
use super::{
    Book, CHART_WRITE_TABLE, Item, Node, Result, SemanticLimits, anchor_cells, chart_value_at,
    new_chart,
};
use crate::format::chart::{self, FormatKey, Summary, defaults::Notices, formatting::Field};
use crate::format::xlsx::node::SheetHandle;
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
    // Only parse chart parts with the manual layout or deterministic series ID we can reproduce.
    if memchr::memmem::find(xml, b"<c:manualLayout>").is_none() {
        memchr::memmem::find(xml, b"{4C495443-4849-4000-8000-")?;
    }
    let summary = Summary::read(xml).ok()?;
    let spec = summary.spec()?;
    if spec.series().len() > chart::NUMBERED_SERIES.len() {
        return None;
    }
    let mut props = Props::new().with(Key::wire("name"), name);
    let cells = Some(anchor_cells(&anchor));
    for (i, key) in CHART_WRITE_TABLE.props.iter().enumerate() {
        if key.access.get
            && key.access.add
            && (summary.extended || classic(CHART_WRITE_TABLE.format_key(i)))
            && let Some(v) = chart_value_at(&summary, cells, i)
        {
            props.push(Key::wire(key.name), v.to_string());
        }
    }
    if let Some(title) = spec.value_axis_title() {
        props.push(Key::wire("axisTitle"), title.to_owned());
    }
    for (i, series) in spec.series().iter().enumerate() {
        props.push(
            Key::wire(chart::dotted_key(i + 1, chart::SeriesField::Name)),
            series.name.clone(),
        );
        props.push(
            Key::wire(chart::dotted_key(i + 1, chart::SeriesField::Values)),
            chart::join_values(&series.values),
        );
    }
    // Never replay stale cell caches as literals or discard unknown elements.
    let notices = Notices::begin();
    let built = new_chart(host, &CHART_WRITE_TABLE, &props, limits).ok()?;
    (spec.variant().kind.matches_rebuild(xml, &built.xml)
        && built.anchor == anchor
        && notices.collect(Some(&props), 0).is_empty())
    .then_some(props)
}

// Use the individual coordinates so the shorthand does not assign the plot twice.
// Leave implicit formatting defaults to the author. The byte comparison checks
// that the command carries everything this chart needs.
fn classic(key: Option<FormatKey>) -> bool {
    use FormatKey as K;
    match key {
        None | Some(K::Colors | K::ComboTypes | K::SecondaryAxis | K::LegendOverlay) => true,
        Some(K::Formatting(Field::PlotLayout)) => false,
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
