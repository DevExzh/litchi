//! Splice cell changes without regenerating neighboring text or annotations.

use super::{CellValue, RowEdit, Span, TABLE_NAMESPACE, codec, is_element};
use crate::advanced::sheet_features::{runs::split_markup, set_attr};
use crate::worksheet::Row;
use litchi_core::Result;

pub(super) fn splice(
    xml: &str,
    spans: &[Span],
    row: usize,
    before: &Row,
    after: &Row,
    limit: usize,
) -> Result<Option<RowEdit>> {
    if before.style_name != after.style_name
        || before.default_cell_style_name != after.default_cell_style_name
        || before.repeat != after.repeat
    {
        return Ok(None);
    }
    let first = before
        .cells
        .iter()
        .zip(&after.cells)
        .take_while(|(a, b)| a == b)
        .count();
    let suffix = before.cells[first..]
        .iter()
        .rev()
        .zip(after.cells[first..].iter().rev())
        .take_while(|(a, b)| a == b)
        .count();
    let original = &before.cells[first..before.cells.len() - suffix];
    let changed = &after.cells[first..after.cells.len() - suffix];
    if spans[row].empty || changed.is_empty() {
        return Ok(None);
    }
    let mut cells = spans
        .iter()
        .enumerate()
        .skip(row + 1)
        .take_while(|(_, s)| s.start < spans[row].end)
        .filter(|(_, s)| {
            s.parent == Some(row)
                && s.namespace.as_deref() == Some(TABLE_NAMESPACE)
                && matches!(s.local.as_str(), "table-cell" | "covered-table-cell")
        })
        .skip(first);
    let next = cells.next();
    let start = next.map_or(spans[row].close_start, |(_, s)| s.start);
    let end = match original.len() {
        0 => start,
        1 => next.map_or(start, |(_, s)| s.end),
        n => cells.nth(n - 2).map_or(start, |(_, s)| s.end),
    };
    if !original.is_empty() && start == end {
        return Ok(None);
    }
    let raw = &xml[start..end];
    if !raw.contains(":annotation") {
        if first == 0 && suffix == 0 {
            return Ok(None);
        }
        let mut attrs = super::RowAttributes::default();
        super::validate_rewritable_row(
            xml,
            spans,
            row,
            super::RowRewriteMode::Owned,
            Some(&mut attrs),
        )?;
        let mut replacement = String::new();
        for c in changed {
            codec::write_cell_bounded(&mut replacement, c, limit, attrs.calcext, true)?;
        }
        return Ok(Some(RowEdit {
            start,
            end,
            replacement,
        }));
    }

    let ([old], Some((index, cell))) = (original, next) else {
        return Ok(None);
    };
    let mut children = spans[index + 1..].iter().take_while(|s| s.start < cell.end);
    if !children
        .clone()
        .any(|s| is_element(s, super::OFFICE_NAMESPACE, "annotation"))
    {
        return Ok(None);
    }
    // Split a small repeated string without flattening its annotation.
    let tag = &xml[cell.start..cell.tag_end];
    // Named annotations cannot be copied onto the resulting cells.
    if old.repeat() == 1
        || changed.len() > 3
        || changed.iter().map(|c| c.repeat()).sum::<usize>() != old.repeat()
        || raw.contains("office:name")
        || raw.contains("xml:id")
        || !matches!(old.value, CellValue::Text(_))
        || old.formula.is_some()
        || !old.hyperlinks.is_empty()
        || tag.contains(":string-value")
        || raw.len() > limit / changed.len()
        || (changed.len() > 1 && !tag.contains("table:number-columns-repeated="))
    {
        return Ok(None);
    }
    let mut paragraphs = children
        .clone()
        .filter(|s| s.parent == Some(index) && is_element(s, codec::TEXT_NAMESPACE, "p"));
    let Some(p) = paragraphs.next() else {
        return Ok(None);
    };
    if paragraphs.next().is_some()
        || p.empty
        || p.qname != "text:p"
        || children.any(|s| {
            s.start > p.start
                && s.start < p.end
                && !(s.namespace.as_deref() == Some(codec::TEXT_NAMESPACE)
                    && matches!(s.local.as_str(), "s" | "tab" | "line-break"))
        })
    {
        return Ok(None);
    }
    let mut replacement = String::new();
    for c in changed {
        if !matches!(c.value, CellValue::Text(_))
            || c.formula != old.formula
            || c.style_name != old.style_name
            || c.range_source != old.range_source
            || c.merge != old.merge
            || !c.hyperlinks.is_empty()
        {
            return Ok(None);
        }
        if changed.len() == 1 {
            replacement.push_str(tag);
        } else {
            replacement.push_str(&set_attr(
                tag,
                "table:number-columns-repeated",
                (c.repeat() > 1).then(|| c.repeat().to_string()).as_deref(),
            )?);
        }
        replacement.push_str(&xml[cell.tag_end..p.tag_end]);
        if c.equivalent_run(old) {
            replacement.push_str(&xml[p.tag_end..p.close_start]);
        } else {
            replacement.push_str(&litchi_odf_common::text::inline(&c.text));
        }
        replacement.push_str(&xml[p.close_start..cell.end]);
    }
    let bytes = split_markup(replacement)?;
    Ok(Some(RowEdit {
        start: cell.start,
        end: cell.end,
        replacement: String::from_utf8(bytes).map_err(|_| super::invalid("invalid ODS text"))?,
    }))
}
