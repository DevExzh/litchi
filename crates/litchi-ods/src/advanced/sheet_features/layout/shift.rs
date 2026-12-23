//! A single structural change on a sheet with wrapped rows. Only the
//! addressed run changes. In particular an append is outside the last group.

use super::super::{after_rows, invalid, row_runs, set_attr, splice_sheet, tag_parts};
use crate::advanced::{
    LogicalRowOperation, OFFICE, Result, Span, TABLE, sheet_copy_element_supported,
};
use crate::worksheet::codec::write_rows_bounded;

pub(in crate::advanced) fn shift(
    source: &[u8],
    xml: &str,
    spans: &[Span],
    table: usize,
    operations: &[LogicalRowOperation],
    max: usize,
) -> Result<Vec<u8>> {
    let (index, insert) = match operations {
        [LogicalRowOperation::Insert { at, rows }] => {
            for row in rows {
                crate::advanced::audit_inserted_row(row)?;
            }
            (*at, Some(rows))
        },
        [LogicalRowOperation::Remove { at, count: 1 }] => (*at, None),
        _ => return invalid("grouped sheets require a single row insertion or removal"),
    };
    let sheet = &spans[table];
    let parent = sheet
        .parent
        .ok_or_else(|| super::invalid_error("missing spreadsheet"))?;
    // Styles and Calc's empty forms container have no coordinates. As for
    // ordinary shifts, never move a reference without updating its owner.
    for s in &spans[parent + 1..] {
        if s.start >= spans[parent].end {
            break;
        }
        if matches!(s.namespace.as_deref(), Some(TABLE))
            && matches!(
                s.local.as_str(),
                "calculation-settings" | "iteration" | "named-expressions"
            )
            || s.namespace.as_deref() == Some(OFFICE) && s.local == "forms" && s.tag_end == s.end
        {
            continue;
        }
        if !sheet_copy_element_supported(s)
            || tag_parts(&xml[s.start..s.tag_end])?
                .1
                .iter()
                .any(|(key, _)| {
                    !key.starts_with("xmlns")
                        && !matches!(
                            key.as_str(),
                            "table:name"
                                | "table:style-name"
                                | "table:default-cell-style-name"
                                | "table:visibility"
                                | "table:display"
                                | "table:number-rows-repeated"
                                | "table:number-columns-repeated"
                                | "office:value-type"
                                | "calcext:value-type"
                                | "office:value"
                                | "office:date-value"
                                | "office:boolean-value"
                                | "office:time-value"
                                | "office:currency"
                                | "office:string-value"
                                | "text:style-name"
                                | "text:c"
                        )
                })
        {
            return invalid("grouped row shift would move dependent or unknown content");
        }
    }
    let rows = row_runs(xml, spans, table)?;
    let at = u32::try_from(index).map_err(|_| super::invalid_error("invalid row position"))?;
    let total = rows.last().map_or(0, |r| r.first.saturating_add(r.repeat));
    if at > total || insert.is_none() && at == total {
        return invalid("invalid row position");
    }
    let mut markup = String::new();
    let range = if let Some(run) = rows.iter().find(|r| at < r.first + r.repeat) {
        let s = &spans[run.span];
        let repeat = |n: u32| -> Result<String> {
            let tag = set_attr(
                &xml[s.start..s.tag_end],
                "table:number-rows-repeated",
                (n > 1).then(|| n.to_string()).as_deref(),
            )?;
            Ok(tag + &xml[s.tag_end..s.end])
        };
        if let Some(data) = insert {
            if at == run.first {
                markup = write_rows_bounded(data, max)?;
                s.start..s.start
            } else {
                markup = repeat(at - run.first)?;
                markup.push_str(&write_rows_bounded(data, max)?);
                markup.push_str(&repeat(run.repeat - (at - run.first))?);
                s.start..s.end
            }
        } else if run.repeat > 1 {
            markup = repeat(run.repeat - 1)?;
            s.start..s.end
        } else {
            // Removing a group's last member also removes its empty wrappers.
            let mut outer = s;
            while let Some(p) = outer.parent.filter(|&i| i != table) {
                let w = &spans[p];
                if !xml[w.tag_end..outer.start].trim().is_empty()
                    || !xml[outer.end..w.close_start].trim().is_empty()
                {
                    break;
                }
                outer = w;
            }
            outer.start..outer.end
        }
    } else {
        let pos = after_rows(spans, table);
        markup = write_rows_bounded(insert.map_or(&[][..], |v| v.as_slice()), max)?;
        pos..pos
    };
    splice_sheet(source, vec![(range, super::compact(markup)?)], max)
}
