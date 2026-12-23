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
                let span = &spans[index];
                if count == source.repeat()
                    && !span.empty
                    && row.style_name == source.style_name
                    && row.default_cell_style_name == source.default_cell_style_name
                    && xml[span.tag_end..span.close_start].contains(['\n', '\r'])
                {
                    let edit = changed_cells(spans, index, source, row, budget)?;
                    budget -= edit.replacement.len();
                    edits.push(edit);
                } else {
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

// In indented input a cell's stored text can include the whitespace around
// its paragraphs. Reauthoring a sibling would turn that into extra paragraphs.
fn changed_cells(
    spans: &[Span],
    index: usize,
    before: &crate::Row,
    after: &crate::Row,
    budget: usize,
) -> Result<RowEdit> {
    let old = &before.cells;
    let new = &after.cells;
    let prefix = old.iter().zip(new).take_while(|(a, b)| a == b).count();
    let suffix = old[prefix..]
        .iter()
        .rev()
        .zip(new[prefix..].iter().rev())
        .take_while(|(a, b)| a == b)
        .count();
    let row = &spans[index];
    let mut start = row.close_start;
    let mut end = row.close_start;
    let mut n = 0;
    for span in &spans[index + 1..] {
        if span.start >= row.end {
            break;
        }
        if span.parent == Some(index) {
            if n == prefix {
                start = span.start;
            }
            n += 1;
            if n == old.len() - suffix {
                end = span.end;
            }
        }
    }
    if n != old.len() {
        return Err(invalid("invalid grouped cell inventory"));
    }
    if prefix + suffix == n {
        end = start;
    }
    let mut replacement = String::new();
    for cell in &new[prefix..new.len() - suffix] {
        let markup = codec::write_cell_fragment(cell, None)?;
        if replacement.len().saturating_add(markup.len()) > budget {
            return Err(invalid("grouped cell edit exceeds the output limit"));
        }
        replacement.push_str(&markup);
    }
    Ok(RowEdit {
        start,
        end,
        replacement,
    })
}
