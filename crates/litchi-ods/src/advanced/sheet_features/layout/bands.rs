//! Rewrite the wrappers of one worksheet axis without interpreting cell contents.

use super::super::{
    MAX_COLUMNS, MAX_ROWS, Result, TABLE, after_rows, column_runs, content, invalid,
    is_self_closing_span, row_runs, select_sheet, set_attr, splice_part, tag_parts,
};
use std::ops::Range;

/// Worksheet groups in document order and the contiguous print title band.
/// Coordinates are zero-based with an exclusive end.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Bands {
    /// Each group precedes its children. A true flag means collapsed.
    pub groups: Vec<(Range<u32>, bool)>,
    /// Repeated print titles. An empty range denotes disjoint source titles.
    pub titles: Option<Range<u32>>,
}

impl Bands {
    /// Set the depth and innermost group display of one line without
    /// changing the depth or display on either side.
    ///
    /// # Errors
    /// Returns an error for a collapsed line with no outline.
    pub fn set_line(&mut self, at: u32, level: Option<u32>, collapsed: Option<bool>) -> Result<()> {
        if at >= MAX_ROWS || level.is_some_and(|n| n > 7) {
            return invalid("invalid ODS outline position or level");
        }
        let current = self.groups.iter().filter(|(r, _)| r.contains(&at)).count();
        let depth = level.map_or_else(
            || current.max(usize::from(collapsed == Some(true))),
            |n| n as usize,
        );
        if depth == 0 && collapsed == Some(true) {
            return invalid("a collapsed line requires an outline level");
        }
        let mut out = Vec::new();
        let mut n = 0;
        for (range, state) in &self.groups {
            if !range.contains(&at) {
                out.push((range.clone(), *state));
                continue;
            }
            n += 1;
            if n < depth || (n == depth && collapsed.is_none_or(|b| b == *state)) {
                out.push((range.clone(), *state));
                continue;
            }
            if range.start < at {
                out.push((range.start..at, *state));
            }
            if n == depth {
                out.push((at..at + 1, !state));
            }
            if at + 1 < range.end {
                out.push((at + 1..range.end, *state));
            }
        }
        for i in current..depth {
            out.push((at..at + 1, i + 1 == depth && collapsed.unwrap_or(false)));
        }
        out.sort_by_key(|(r, _)| (r.start, std::cmp::Reverse(r.end)));
        self.groups = out;
        Ok(())
    }

    /// Whether the outline and titles fit the supported worksheet grid.
    pub fn replayable(&self, rows: bool) -> bool {
        self.boundaries(rows).is_ok()
    }

    // ODF 1.3 Part 3 §9 permits titles inside groups. Header elements
    // contain lines directly, so close and reopen them at group boundaries.
    fn boundaries(&self, rows: bool) -> Result<Vec<(u32, String)>> {
        let (name, limit) = if rows {
            ("row", MAX_ROWS)
        } else {
            ("column", MAX_COLUMNS)
        };
        let group = format!("table:table-{name}-group");
        let header = format!("table:table-header-{name}s");
        let title = self.titles.clone().unwrap_or(0..0);
        if self.titles.is_some() && (title.is_empty() || title.end > limit) {
            return invalid("invalid or disjoint ODS print titles");
        }
        let mut next = self.groups.iter().peekable();
        let mut ends = Vec::new();
        let mut events = Vec::new();
        let mut at = 0;
        loop {
            let mut tags = String::new();
            if title.start < at && at <= title.end {
                tags.push_str(&format!("</{header}>"));
            }
            while ends.last() == Some(&at) {
                tags.push_str(&format!("</{group}>"));
                ends.pop();
            }
            while let Some((range, collapsed)) = next.next_if(|(r, _)| r.start == at) {
                if range.is_empty()
                    || range.end > ends.last().copied().unwrap_or(limit)
                    || ends.len() >= 7
                {
                    return invalid("invalid ODS group extent or nesting");
                }
                let display = if *collapsed {
                    r#" table:display="false""#
                } else {
                    ""
                };
                tags.push_str(&format!("<{group}{display}>"));
                ends.push(range.end);
            }
            if title.contains(&at) {
                tags.push_str(&format!("<{header}>"));
            }
            if !tags.is_empty() {
                events.push((at, tags));
            }
            let mut stop = next.peek().map_or(u32::MAX, |(r, _)| r.start);
            if let Some(&end) = ends.last() {
                stop = stop.min(end);
            }
            if title.start > at {
                stop = stop.min(title.start);
            }
            if title.end > at {
                stop = stop.min(title.end);
            }
            if stop == u32::MAX {
                break;
            }
            if stop <= at {
                return invalid("ODS groups must follow document order");
            }
            at = stop;
        }
        Ok(events)
    }
}

pub(crate) fn set(
    source: &[u8],
    sheet: &str,
    rows: bool,
    bands: &Bands,
    max: usize,
) -> Result<Vec<u8>> {
    let events = bands.boundaries(rows)?;
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    let root = &spans[table];
    let (runs, repeat, blank, tail) = if rows {
        (
            row_runs(&xml, &spans, table)?,
            "table:number-rows-repeated",
            "<table:table-row>",
            "<table:table-cell/></table:table-row>",
        )
    } else {
        (
            column_runs(&xml, &spans, table)?,
            "table:number-columns-repeated",
            "<table:table-column/>",
            "",
        )
    };
    let mut start = after_rows(&spans, table);
    if !rows
        && let Some(row) = spans.iter().find(|s| {
            s.parent == Some(table)
                && s.namespace.as_deref() == Some(TABLE)
                && matches!(
                    s.local.as_str(),
                    "table-row" | "table-rows" | "table-header-rows" | "table-row-group"
                )
        })
    {
        start = row.start;
    }
    let mut end = start;
    let mut remove = Vec::new();
    let mut previous = 0;
    for run in &runs {
        let mut i = run.span;
        let line = &spans[i];
        let tag = &xml[line.start..line.tag_end];
        // The run collector and splitter both address the literal table
        // attribute. An aliased count would place every later boundary
        // at the wrong logical line.
        let suffix = &repeat["table".len()..];
        if !tag.starts_with("<table:")
            || (tag.contains(suffix)
                && tag_parts(tag)?
                    .1
                    .iter()
                    .any(|(k, _)| k != repeat && k.ends_with(suffix)))
            || run
                .first
                .checked_add(run.repeat)
                .is_none_or(|end| end == u32::MAX)
        {
            return invalid("ODS outline edits need table-prefixed lines with valid repetitions");
        }
        while let Some(parent) = spans[i].parent.filter(|&p| p != table) {
            let outer = &spans[parent];
            if outer.start >= previous {
                if tag_parts(&xml[outer.start..outer.tag_end])?
                    .1
                    .iter()
                    .any(|(key, _)| key != "table:display")
                {
                    return invalid("ODS outline wrapper has additional attributes");
                }
                remove.push(outer.start..outer.tag_end);
                remove.push(outer.close_start..outer.end);
            }
            i = parent;
        }
        if run.first == 0 {
            start = spans[i].start;
        }
        end = spans[i].end;
        previous = line.end;
    }
    // Remove only the old wrappers, retaining comments and extensions
    // in the gaps between runs. Never join adjacent physical rows.
    remove.sort_by_key(|r| r.start);
    let mut remove = remove.into_iter().peekable();
    let mut next = events.into_iter().peekable();
    let mut pos = start;
    let mut out = String::new();
    let mut at = 0_u32;
    // New workbooks can have an empty table. ODF requires at least one
    // column declaration and one row, in that order.
    let has_other_axis = spans.iter().any(|span| {
        span.parent == Some(table)
            && span.namespace.as_deref() == Some(TABLE)
            && match span.local.as_str() {
                "table-column"
                | "table-columns"
                | "table-column-group"
                | "table-header-columns" => rows,
                "table-row" | "table-rows" | "table-row-group" | "table-header-rows" => !rows,
                _ => false,
            }
    });
    if rows && !has_other_axis {
        out.push_str("<table:table-column/>");
    }

    for line in runs
        .iter()
        .map(|r| Some((&spans[r.span], r.repeat)))
        .chain([None])
    {
        // A soft page break belongs inside the new wrapper with its row.
        if let Some((_, tags)) = next.next_if(|(i, _)| *i == at) {
            out.push_str(&tags);
        }
        let gap_end = line.map_or(end, |(s, _)| s.start);
        while let Some(range) = remove.next_if(|r| r.start < gap_end) {
            out.push_str(&xml[pos..range.start]);
            pos = range.end;
        }
        out.push_str(&xml[pos..gap_end]);
        let (tag, body, stop) = if let Some((span, count)) = line {
            pos = span.end;
            (
                &xml[span.start..span.tag_end],
                &xml[span.tag_end..span.end],
                at + count,
            )
        } else {
            (blank, tail, u32::MAX)
        };
        let first = at;
        loop {
            if let Some((_, tags)) = next.next_if(|(i, _)| *i == at) {
                out.push_str(&tags);
            }
            let until = next.peek().map_or(stop, |(i, _)| stop.min(*i));
            if until == u32::MAX {
                break;
            }
            if at == first && until == stop {
                out.push_str(tag);
            } else {
                let n = until - at;
                out.push_str(&set_attr(
                    tag,
                    repeat,
                    (n > 1).then(|| n.to_string()).as_deref(),
                )?);
            }
            if out.len().saturating_add(body.len()) > max {
                return invalid("ODS outline exceeds the package limit");
            }
            out.push_str(body);
            at = until;
            if at == stop {
                break;
            }
        }
    }
    if !rows && !has_other_axis {
        out.push_str("<table:table-row><table:table-cell/></table:table-row>");
    }
    let range = if is_self_closing_span(&xml, root)? {
        let name = super::super::super::start_qname(&xml, root)?;
        out = format!("{}>{out}</{name}>", &xml[root.start..root.tag_end - 2]);
        root.start..root.end
    } else {
        start..end
    };
    splice_part(source, "content.xml", vec![(range, out.into_bytes())], max)
}
