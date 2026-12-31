//! Keep cell changes inside the original physical rows, even when the
//! candidate compacts equal rows on opposite sides of a wrapper.

use super::{
    Result, RowAttributes, RowEdit, RowRewriteMode, Sheet, Span, TABLE_NAMESPACE, cell_text, codec,
    invalid, is_element, validate_rewritable_row,
};

pub(super) fn rows(spans: &[Span], table: usize) -> Vec<usize> {
    let mut rows = Vec::new();
    let mut walk = crate::worksheet::lines::Lines::new(table, true);
    for (i, span) in spans.iter().enumerate().skip(table + 1) {
        if span.start >= spans[table].end {
            break;
        }
        if span.namespace.as_deref() == Some(TABLE_NAMESPACE)
            && walk.visit(span.parent, i, span.local.as_bytes())
        {
            rows.push(i);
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
                if count == source.repeat()
                    && let Some(edit) =
                        cell_text::splice(xml, spans, index, source, row, mode, budget)?
                {
                    budget = budget.saturating_sub(edit.replacement.len());
                    edits.push(edit);
                } else {
                    if replacement.is_empty() {
                        validate_rewritable_row(xml, spans, index, mode, Some(&mut attrs))?;
                    }
                    // Edits at both ends of a row can leave cells in the
                    // middle with producer-specific text or formula spelling.
                    // Keep their exact bytes when the run boundaries agree.
                    let pairs = source.cells.iter().zip(&row.cells);
                    if count == source.repeat()
                        && source.style_name == row.style_name
                        && source.default_cell_style_name == row.default_cell_style_name
                        && source.cells.len() == row.cells.len()
                        && pairs.clone().all(|(a, b)| a.repeat() == b.repeat())
                        && pairs.clone().any(|(a, b)| a == b)
                    {
                        let mut cells = spans[index + 1..]
                            .iter()
                            .take_while(|s| s.start < spans[index].end)
                            .filter(|s| s.parent == Some(index));
                        for (a, b) in pairs {
                            let cell = cells
                                .next()
                                .ok_or_else(|| invalid("missing ODS cell in a changed row"))?;
                            if a != b {
                                let mut markup = String::new();
                                codec::write_cell_bounded(
                                    &mut markup,
                                    b,
                                    budget,
                                    attrs.source,
                                    true,
                                )?;
                                budget -= markup.len();
                                edits.push(RowEdit {
                                    start: cell.start,
                                    end: cell.end,
                                    replacement: markup,
                                });
                            }
                        }
                    } else {
                        codec::write_row_with_calcext_bounded(
                            &mut replacement,
                            row,
                            count,
                            budget,
                            true,
                            attrs.source,
                            attrs.visibility,
                        )?;
                    }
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
                codec::SourceAttributes::default(),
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
