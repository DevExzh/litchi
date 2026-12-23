//! A single structural change on a sheet with wrapped rows. Only the
//! addressed run changes. In particular an append is outside the last group.

use super::super::{after_rows, invalid, row_runs, set_attr, splice_sheet, tag_parts};
use crate::advanced::{
    LogicalRowOperation, OFFICE, Result, Span, TABLE, sheet_copy_element_supported,
};
use crate::advanced::{SheetCopyNamespace, sheet_copy_attribute_supported, sheet_copy_namespace};
use crate::worksheet::codec::write_rows_bounded;

fn movable(key: &str, s: &Span) -> bool {
    let Some((prefix, name)) = key.split_once(':') else {
        return key == "xmlns";
    };
    let namespace = match prefix {
        "table" => SheetCopyNamespace::Table,
        "office" => SheetCopyNamespace::Office,
        "text" => SheetCopyNamespace::Text,
        "calcext" => return name == "value-type",
        "xml" => SheetCopyNamespace::Xml,
        "xmlns" => return true,
        _ => return false,
    };
    !name.ends_with("-spanned")
        && sheet_copy_attribute_supported(
            sheet_copy_namespace(s.namespace.as_deref().unwrap_or_default().as_bytes()),
            s.local.as_bytes(),
            namespace,
            name.as_bytes(),
        )
}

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
            let markup = match rows.as_slice() {
                [row] if row.cells.is_empty() && row.repeat() == 1 => {
                    super::super::row_markup(1, &[], "", None)
                },
                _ => write_rows_bounded(rows, max)?,
            };
            (*at, Some(markup))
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
                .any(|(key, _)| !movable(key, s))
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
        let mut start = spans[..run.span]
            .last()
            .filter(|prev| {
                prev.parent == s.parent
                    && super::is_element(prev, crate::advanced::TEXT, "soft-page-break")
            })
            .map_or(s.start, |prev| prev.start);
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
                markup = data;
                start..start
            } else {
                markup = repeat(at - run.first)?;
                markup.push_str(&data);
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
                if !xml[w.tag_end..start].trim().is_empty()
                    || !xml[outer.end..w.close_start].trim().is_empty()
                {
                    break;
                }
                outer = w;
                start = w.start;
            }
            if total == 1 {
                markup = super::super::row_markup(1, &[], "", None);
            }
            start..outer.end
        }
    } else {
        let pos = after_rows(spans, table);
        markup = insert.unwrap_or_default();
        if sheet.tag_end == sheet.end {
            markup.insert_str(0, "<table:table-column/>");
        }
        let edit = super::super::drawing::insert(xml, sheet, pos, markup)?;
        return splice_sheet(source, vec![edit], max);
    };
    splice_sheet(source, vec![(range, super::compact(markup)?)], max)
}
