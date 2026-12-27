//! ChartEx replay for worksheet charts with inline data.
use super::{
    Book, CHART_WRITE_TABLE, Item, Node, Result, SemanticLimits, anchor_cells, chart_value_at,
    new_chart,
};
use crate::format::chart::{self, Summary, defaults::Notices};
use crate::format::xlsx::node::SheetHandle;
use crate::{Key, Props};
use litchi_xlsx::{builder::chart::Anchor, drawing::edit::Placement};

impl Node<'_> {
    /// Return whether any frame still needs the sheet's omitted-chart warning.
    pub(crate) fn dump_charts(&self, emit: &mut dyn FnMut(Props<'static>)) -> Result<bool> {
        let Item::Sheet(sheet) = self.item() else {
            return Ok(false);
        };
        let count = self.file().sheet_chart_count(sheet.position)?;
        let limits = SemanticLimits::default();
        let host = Book::new(self.file(), sheet.position, &limits);
        let mut kept = 0;
        let mut visit = |name, placement, xml: &[u8]| {
            if let Some(props) = rebuild(&host, &limits, name, placement, xml) {
                emit(props);
                kept += 1;
            }
        };
        match &sheet.handle {
            SheetHandle::Source { sheet } => sheet.visit_extended_charts(&mut visit)?,
            SheetHandle::Eager { sheet, .. } => sheet.visit_extended_charts(&mut visit)?,
        }
        Ok(count != kept)
    }
}

fn rebuild(
    host: &Book<'_>,
    limits: &SemanticLimits,
    name: Option<String>,
    placement: Option<Placement>,
    xml: &[u8],
) -> Option<Props<'static>> {
    let Placement::TwoCell { from, to } = placement? else {
        return None;
    };
    let mut anchor = Anchor::new(from.col, from.row, to.col, to.row);
    (anchor.from_col_offset, anchor.from_row_offset) = (from.col_offset, from.row_offset);
    (anchor.to_col_offset, anchor.to_row_offset) = (to.col_offset, to.row_offset);
    // Every series the author writes has a deterministic uniqueId. Skip
    // external parts before reading their caches or allocating a summary.
    if memchr::memmem::find(xml, b"{4C495443-4849-4000-8000-").is_none() {
        return None;
    }
    let summary = Summary::read(xml).ok()?;
    let spec = summary.spec()?;
    if !summary.extended || spec.series().len() > chart::NUMBERED_SERIES.len() {
        return None;
    }
    let mut props = Props::new().with(Key::wire("name"), name?);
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
    (built.xml == xml && built.anchor == anchor && notices.collect(Some(&props), 0).is_empty())
        .then_some(props)
}
