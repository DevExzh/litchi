//! ChartEx replay for worksheet charts with inline data.
use super::{
    Book, CHART_WRITE_TABLE, Item, Node, Result, SemanticLimits, anchor_cells, chart_value_at,
    new_chart,
};
use crate::format::chart::{self, Summary, defaults::Notices};
use crate::format::xlsx::node::SheetHandle;
use crate::{Key, Props};
use litchi_xlsx::builder::chart::Anchor;

impl Node<'_> {
    /// The count includes charts the visitor could not reproduce.
    pub(crate) fn dump_charts(
        &self,
        spent: &mut usize,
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
            SheetHandle::Source { sheet } => sheet.visit_charts_for_dump(spent, &mut visit)?,
            SheetHandle::Eager { sheet, .. } => sheet.visit_charts_for_dump(spent, &mut visit)?,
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
    // Every series the author writes has a deterministic uniqueId. Skip
    // external parts before reading their caches or allocating a summary.
    memchr::memmem::find(xml, b"{4C495443-4849-4000-8000-")?;
    let summary = Summary::read(xml).ok()?;
    let spec = summary.spec()?;
    if !summary.extended || spec.series().len() > chart::NUMBERED_SERIES.len() {
        return None;
    }
    let mut props = Props::new().with(Key::wire("name"), name);
    let cells = Some(anchor_cells(&anchor));
    for (i, key) in CHART_WRITE_TABLE.props.iter().enumerate() {
        if key.access.get
            && key.access.add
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
