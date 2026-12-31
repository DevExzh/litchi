//! Insert bare rows at increasing logical positions in a single publication.

use super::{
    Change, Grid, LogicalRowOperation, MAX_ROWS, Result, after_rows, filtered, invalid, put,
    put_lines, sf,
};
use crate::advanced::bounded_append;

pub(super) fn batch(
    source: &[u8],
    grid: &Grid<'_>,
    ops: &[LogicalRowOperation],
    max: usize,
) -> Result<Vec<u8>> {
    let Grid {
        xml, spans, table, ..
    } = *grid;
    let rows = sf::row_runs(xml, spans, table)?;
    let total = rows.last().map_or(0, |r| r.first.saturating_add(r.repeat));
    // Positions are measured in the result of the preceding command.
    // Several insertions may share one boundary of the original grid.
    let mut at = Vec::with_capacity(ops.len());
    let mut previous = 0u32;
    for op in ops {
        let LogicalRowOperation::Insert {
            at: index,
            rows: added,
        } = op
        else {
            return invalid("ODS grouped row changes require consecutive insertions");
        };
        let index = u32::try_from(*index).unwrap_or(u32::MAX);
        let count = u32::try_from(at.len()).unwrap_or(u32::MAX);
        if !matches!(added.as_slice(),[r] if r==&crate::Row::new())
            || index < previous
            || index > total.saturating_add(count)
            || index >= MAX_ROWS
        {
            return invalid("ODS bulk insert requires ordered blank rows inside the grid");
        }
        previous = index;
        at.push(
            index
                .saturating_sub(count)
                .max(at.last().copied().unwrap_or(0)),
        );
    }
    let (mut edits, covered) = grid.plan_with_rows(Change::InsertRows(&at), &[])?;
    let refs = edits.len();
    let keep = MAX_ROWS.saturating_sub(u32::try_from(at.len()).unwrap_or(u32::MAX));
    grid.reserve(&rows, keep, at.last().copied().unwrap_or(0), &mut edits)?;
    let mut rest = &at[..];
    for r in rows {
        let Some(&first) = rest.first() else {
            break;
        };
        if first >= r.first + r.repeat {
            continue;
        }
        let s = &spans[r.span];
        let filtered = filtered(xml, s)?;
        let end = r.first + r.repeat;
        let n = rest.partition_point(|&x| x < end);
        let (mut cuts, tail) = rest.split_at(n);
        rest = tail;
        if cuts.last() == Some(&r.first) {
            let pos = spans[..r.span]
                .last()
                .filter(|p| p.parent == s.parent && sf::is_element(p, sf::TEXT, "soft-page-break"))
                .map_or(s.start, |p| p.start);
            put(
                &mut edits,
                pos..pos,
                covered.row(r.first, blank(n, filtered)?)?,
            );
            continue;
        }
        let inner = super::columns::nested(s, &mut edits[..refs]);
        let mut start = r.first;
        let mut text = String::new();
        let piece = |start, end| {
            grid.fragment(
                &r,
                end - start,
                "table:number-rows-repeated",
                inner,
                start == r.first,
            )
        };
        while let Some(&cut) = cuts.first() {
            if start < cut {
                bounded_append(&mut text, &piece(start, cut)?, max)?;
            }
            let count = cuts.partition_point(|&x| x == cut);
            bounded_append(&mut text, &covered.row(cut, blank(count, filtered)?)?, max)?;
            cuts = &cuts[count..];
            start = cut;
        }
        if start < end.min(keep) {
            bounded_append(&mut text, &piece(start, end.min(keep))?, max)?;
        }
        super::columns::consume(inner);
        put_lines(&mut edits, s.start..s.end, text)?;
    }
    edits.retain(|(r, b)| !r.is_empty() || !b.is_empty());
    if let Some(&first) = rest.first() {
        if first != total {
            return invalid("ODS bulk insertion splits a repeated row");
        }
        let pos = after_rows(spans, table);
        put(&mut edits, pos..pos, blank(rest.len(), false)?);
    }
    grid.publish(source, Change::InsertRows(&at), edits, max)
}

fn blank(count: usize, filtered: bool) -> Result<String> {
    let n = u32::try_from(count).map_err(|_| sf::invalid_error("too many inserted rows"))?;
    let mut text = sf::row_markup(n, &[], "", None);
    if filtered {
        text.insert_str("<table:table-row".len(), r#" table:visibility="filter""#);
    }
    Ok(text)
}
