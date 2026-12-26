//! Insert a drawing in one logical cell. Split only its containing runs.
use super::super::{
    Group, MAX_COLUMNS, MAX_ROWS, RowRun, Span, Splice, after_rows, cell_runs, invalid, row_markup,
    row_runs, run_markup, runs,
};
use litchi_core::Result;

fn containing(runs: &[RowRun], n: u32) -> Option<&RowRun> {
    runs.iter().find(|r| n >= r.first && n - r.first < r.repeat)
}

fn within(
    xml: &str,
    span: &Span,
    run: &RowRun,
    n: u32,
    repeat: &str,
    change: Splice,
) -> Result<Splice> {
    if run.repeat == 1 {
        return Ok(change);
    }
    let mut raw = xml[span.start..span.end].to_owned();
    let (range, bytes) = change;
    raw.replace_range(
        range.start - span.start..range.end - span.start,
        &String::from_utf8_lossy(&bytes),
    );
    let split = span.tag_end - span.start - usize::from(xml[..span.tag_end].ends_with("/>"));
    let group = Group {
        first: n,
        length: 1,
        body: raw.split_off(split),
        tag: raw,
    };
    let markup = run_markup(xml, span, run.first, run.repeat, repeat, &[group])?;
    Ok((span.start..span.end, runs::split_markup(markup)?))
}

pub(in crate::advanced::sheet_features) fn insert(
    xml: &str,
    spans: &[Span],
    table: usize,
    (row, col): (u32, u32),
    element: String,
) -> Result<Splice> {
    if row >= MAX_ROWS || col >= MAX_COLUMNS {
        return invalid("the anchor is outside the worksheet");
    }
    let rows = row_runs(xml, spans, table)?;
    let r = containing(&rows, row);
    let cells = r
        .map(|r| cell_runs(xml, spans, r.span))
        .transpose()?
        .unwrap_or_default();
    let after = |runs: &[RowRun]| runs.last().map_or(0, |r| r.first.saturating_add(r.repeat));
    let mut markup = String::new();
    if col > after(&cells) {
        markup = format!(
            r#"<table:table-cell table:number-columns-repeated="{}"/>"#,
            col - after(&cells)
        );
    }
    if let Some(r) = r {
        let s = &spans[r.span];
        let edit = if let Some(c) = containing(&cells, col) {
            let cell = &spans[c.span];
            if cell.local != "table-cell" {
                return invalid("the anchor is a covered cell");
            }
            let change = super::insert(xml, cell, cell.close_start, element)?;
            within(xml, cell, c, col, "table:number-columns-repeated", change)?
        } else {
            let at = cells.last().map_or(s.close_start, |c| spans[c.span].end);
            super::insert(
                xml,
                s,
                at,
                format!("{markup}<table:table-cell>{element}</table:table-cell>"),
            )?
        };
        return within(xml, s, r, row, "table:number-rows-repeated", edit);
    }
    let gap = if row > after(&rows) {
        row_markup(row - after(&rows), &[], "", None)
    } else {
        String::new()
    };
    let row = format!(
        "{gap}<table:table-row>{markup}<table:table-cell>{element}</table:table-cell></table:table-row>"
    );
    super::insert(xml, &spans[table], after_rows(spans, table), row)
}

/// A frame moves with its bytes and style references. A group cannot move
/// just one of its children to another cell.
pub(crate) fn relocate(
    source: &[u8],
    sheet: &str,
    index: usize,
    cell: (u32, u32),
    limit: usize,
) -> Result<Vec<u8>> {
    use super::super::{
        DrawingKind, TABLE, content, drawing_spans, invalid_error, is_element, select_sheet,
        splice_sheet,
    };
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    let at = *drawing_spans(&xml, &spans, sheet, DrawingKind::Picture)?
        .get(index)
        .ok_or_else(|| invalid_error("ODS picture is missing"))?;
    let span = &spans[at];
    if !span
        .parent
        .is_some_and(|i| is_element(&spans[i], TABLE, "table-cell"))
    {
        return Err(litchi_core::Error::Unsupported(
            "cannot detach a grouped picture".into(),
        ));
    }
    let insertion = insert(
        &xml,
        &spans,
        table,
        cell,
        xml[span.start..span.end].to_owned(),
    )?;
    splice_sheet(
        source,
        vec![(span.start..span.end, Vec::new()), insertion],
        limit,
    )
}
