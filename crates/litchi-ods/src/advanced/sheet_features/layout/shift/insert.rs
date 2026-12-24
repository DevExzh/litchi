//! Insert bare rows at increasing logical positions in a single publication.

use super::{
    Change, Grid, LogicalRowOperation, MAX_ROWS, Result, Splice, after_rows, invalid, sf,
    splice_sheet,
};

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
            || total.saturating_add(count) >= MAX_ROWS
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
    let mut edits = grid.plan(Change::InsertRows(&at))?;
    let mut rest = &at[..];
    for r in rows {
        let Some(&first) = rest.first() else {
            break;
        };
        if first >= r.first + r.repeat {
            continue;
        }
        if first != r.first {
            return invalid("ODS bulk insertion splits a repeated row");
        }
        let n = rest.partition_point(|&x| x == first);
        let s = &spans[r.span];
        let pos = spans[..r.span]
            .last()
            .filter(|p| p.parent == s.parent && sf::is_element(p, sf::TEXT, "soft-page-break"))
            .map_or(s.start, |p| p.start);
        edits.push(blank(
            pos,
            n,
            sf::attribute(xml, s, b"table:visibility")?.as_deref() == Some("filter"),
        )?);
        rest = &rest[n..];
    }
    if let Some(&first) = rest.first() {
        if first != total {
            return invalid("ODS bulk insertion splits a repeated row");
        }
        let pos = after_rows(spans, table);
        edits.push(blank(pos, rest.len(), false)?);
    }
    splice_sheet(source, edits, max)
}

fn blank(pos: usize, count: usize, filtered: bool) -> Result<Splice> {
    let n = u32::try_from(count).map_err(|_| sf::invalid_error("too many inserted rows"))?;
    let mut text = sf::row_markup(n, &[], "", None);
    if filtered {
        text.insert_str("<table:table-row".len(), r#" table:visibility="filter""#);
    }
    Ok((pos..pos, text.into_bytes()))
}
