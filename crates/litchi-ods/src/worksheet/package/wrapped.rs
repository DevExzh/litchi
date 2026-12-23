//! Keep cell changes inside the original physical rows, even when the
//! candidate compacts equal rows on opposite sides of a wrapper.

use super::{
    Result, RowAttributes, RowEdit, RowRewriteMode, Sheet, Span, TABLE_NAMESPACE, codec, invalid,
    is_element, validate_rewritable_row,
};

pub(super) fn rows(spans: &[Span], table: usize) -> Vec<usize> {
    let mut rows = Vec::new();
    let mut parent = table;
    for (i, span) in spans.iter().enumerate().skip(table + 1) {
        if span.start >= spans[table].end {
            break;
        }
        while parent != table && span.start >= spans[parent].end {
            parent = spans[parent].parent.unwrap_or(table);
        }
        if span.parent == Some(parent) && span.namespace.as_deref() == Some(TABLE_NAMESPACE) {
            match span.local.as_str() {
                "table-row" => rows.push(i),
                "table-row-group" | "table-header-rows" | "table-rows" => parent = i,
                _ => {},
            }
        }
    }
    rows
}

pub(super) fn changes(
    xml: &str,
    spans: &[Span],
    rows: &[usize],
    before: &Sheet,
    after: &Sheet,
    mode: RowRewriteMode,
    mut budget: usize,
) -> Result<Vec<RowEdit>> {
    let mut edits = Vec::new();
    let mut candidate = after.rows.iter();
    let mut current = candidate.next();
    let mut offset = 0;
    for (&index, source) in rows.iter().zip(&before.rows) {
        let mut remaining = source.repeat();
        let mut replacement = String::new();
        let mut attrs = RowAttributes::default();
        while remaining > 0 {
            let row = current.ok_or_else(|| invalid("cell edit would remove grouped rows"))?;
            let count = remaining.min(row.repeat() - offset);
            if count != source.repeat() || !source.equivalent_run(row) {
                if replacement.is_empty() {
                    validate_rewritable_row(xml, spans, index, mode, Some(&mut attrs))?;
                }
                codec::write_row_with_calcext_bounded(
                    &mut replacement,
                    row,
                    count,
                    budget,
                    true,
                    attrs.calcext,
                    attrs.visibility,
                )?;
            }
            remaining -= count;
            offset += count;
            if offset == row.repeat() {
                offset = 0;
                current = candidate.next();
            }
        }
        if !replacement.is_empty() {
            budget -= replacement.len();
            edits.push(RowEdit {
                start: spans[index].start,
                end: spans[index].end,
                replacement,
            });
        }
    }
    if let Some(first) = current {
        let mut replacement = String::new();
        for row in std::iter::once(first).chain(candidate) {
            codec::write_row_with_calcext_bounded(
                &mut replacement,
                row,
                row.repeat() - offset,
                budget,
                true,
                false,
                None,
            )?;
            offset = 0;
        }
        let mut last = *rows.last().ok_or_else(|| invalid("missing grouped row"))?;
        while let Some(p) = spans[last].parent
            && !is_element(&spans[p], TABLE_NAMESPACE, "table")
        {
            last = p;
        }
        let end = spans[last].end;
        edits.push(RowEdit {
            start: end,
            end,
            replacement,
        });
    }
    Ok(edits)
}
