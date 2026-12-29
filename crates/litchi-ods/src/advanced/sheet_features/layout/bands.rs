//! Rewrite the wrappers of one worksheet axis without interpreting cell contents.

use super::super::attributes::{grid_markup, scope};
use super::super::{
    MAX_COLUMNS, MAX_ROWS, Result, TABLE, after_rows, column_runs, content, invalid,
    is_self_closing_span, row_runs, select_sheet, set_attr, splice_sheet, tag_parts,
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
    /// Set the level of a line or the display of its innermost group.
    /// A summary line controls the innermost group ending just before it.
    ///
    /// # Errors
    /// Returns an error for an invalid position, depth or missing summary group.
    pub fn set_line(&mut self, at: u32, level: Option<u32>, collapsed: Option<bool>) -> Result<()> {
        if at >= MAX_ROWS || level.is_some_and(|n| n > 7) {
            return invalid("invalid ODS outline position or level");
        }
        let current = self.groups.iter().filter(|(r, _)| r.contains(&at)).count();
        let depth = level.map_or(current, |n| n as usize);
        if depth == 0 && current != 0 && collapsed == Some(true) {
            return invalid("a removed group cannot be collapsed");
        }
        if depth < current {
            let mut n = 0;
            let mut right = Vec::new();
            self.groups.retain_mut(|(r, flag)| {
                if r.contains(&at) {
                    n += 1;
                    if n > depth {
                        if at + 1 < r.end {
                            right.push((at + 1..r.end, *flag));
                        }
                        r.end = at;
                    }
                }
                r.start < r.end
            });
            let next = self.groups.partition_point(|g| g.0.start <= at);
            let count = right.len();
            self.groups.extend(right);
            self.groups[next..].rotate_right(count);
        }
        // Restrict each extension to the parent just selected. Distinct
        // neighbouring groups under different parents must stay separate.
        let mut parent = 0..MAX_ROWS;
        for d in 0..depth {
            let i = if d < current {
                self.groups
                    .iter()
                    .enumerate()
                    .filter(|(_, g)| g.0.contains(&at))
                    .nth(d)
                    .map(|v| v.0)
                    .ok_or_else(|| super::invalid_error("missing outline parent"))?
            } else {
                let left = self
                    .groups
                    .iter()
                    .position(|g| g.0.end == at && g.0.start >= parent.start);
                let right = self
                    .groups
                    .iter()
                    .position(|g| g.0.start == at + 1 && g.0.end <= parent.end);
                match (left, right) {
                    (Some(l), Some(r)) if l < r => {
                        let (other, flag) = self.groups.remove(r);
                        self.groups[l].0.end = other.end;
                        // The summary on the right survives the join.
                        self.groups[l].1 = flag;
                        l
                    },
                    (Some(_), Some(_)) => return invalid("unordered outline groups"),
                    (Some(l), None) => {
                        self.groups[l].0.end += 1;
                        l
                    },
                    (None, Some(r)) => {
                        self.groups[r].0.start = at;
                        r
                    },
                    (None, None) => {
                        let i = self.groups.partition_point(|g| g.0.start <= at);
                        self.groups.insert(i, (at..at + 1, false));
                        i
                    },
                }
            };
            parent = self.groups[i].0.clone();
        }
        if let Some(flag) = collapsed {
            // In document order the last matching group is the deepest
            // subtotal ending here, or the group containing the line.
            if let Some(group) = self
                .groups
                .iter_mut()
                .rev()
                .find(|(r, _)| r.start <= at && at <= r.end)
            {
                group.1 = flag;
            } else if flag {
                return invalid("no group ends at this summary line");
            }
        }
        Ok(())
    }

    /// Whether the outline and titles fit the supported worksheet grid.
    pub fn replayable(&self, rows: bool) -> bool {
        self.boundaries(rows).is_ok()
    }

    /// Whether group coordinates are ordered, nested and in bounds.
    pub fn groups_valid(&self, rows: bool) -> bool {
        let mut ends = [0; 8];
        ends[0] = if rows { MAX_ROWS } else { MAX_COLUMNS };
        let mut depth = 0;
        let mut prior = 0;
        for (r, _) in &self.groups {
            while depth > 0 && ends[depth] <= r.start {
                depth -= 1;
            }
            if r.is_empty() || r.start < prior || depth == 7 || r.end > ends[depth] {
                return false;
            }
            prior = r.start;
            depth += 1;
            ends[depth] = r.end;
        }
        true
    }

    // ODF 1.3 Part 3 §9 permits titles inside groups. Header elements
    // contain lines directly, so close and reopen them at group boundaries.
    fn boundaries(&self, rows: bool) -> Result<Vec<(u32, String)>> {
        if !self.groups_valid(rows) {
            return invalid("invalid ODS group extent or nesting");
        }
        let (open, hidden, close, header, footer, limit) = if rows {
            (
                "<table:table-row-group>",
                r#"<table:table-row-group table:display="false">"#,
                "</table:table-row-group>",
                "<table:table-header-rows>",
                "</table:table-header-rows>",
                MAX_ROWS,
            )
        } else {
            (
                "<table:table-column-group>",
                r#"<table:table-column-group table:display="false">"#,
                "</table:table-column-group>",
                "<table:table-header-columns>",
                "</table:table-header-columns>",
                MAX_COLUMNS,
            )
        };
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
                tags.push_str(footer);
            }
            while ends.last() == Some(&at) {
                tags.push_str(close);
                ends.pop();
            }
            while let Some((range, collapsed)) = next.next_if(|(r, _)| r.start == at) {
                tags.push_str(if *collapsed { hidden } else { open });
                ends.push(range.end);
            }
            if title.contains(&at) {
                tags.push_str(header);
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
                || s.parent == Some(table)
                    && super::is_element(s, crate::advanced::TEXT, "soft-page-break")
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
            if rows
                && let Some(prev) = spans[..i].last()
                && prev.parent == Some(table)
                && super::is_element(prev, crate::advanced::TEXT, "soft-page-break")
            {
                start = prev.start;
            }
        }
        end = spans[i].end;
        previous = line.end;
    }
    // Remove only the old wrappers, retaining comments and extensions
    // in the gaps between runs. Never join adjacent physical rows.
    remove.sort_by_key(|r| r.start);
    let mut remove = remove.into_iter().peekable();
    let bindings = scope(&xml, &spans, table)?;
    let mut next = events
        .into_iter()
        .map(|(i, tags)| (i, grid_markup(&bindings, tags)))
        .peekable();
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
        out.push_str(&grid_markup(&bindings, "<table:table-column/>".into()));
    }

    let tail = grid_markup(&bindings, tail.to_owned());
    for run in runs.iter().map(Some).chain([None]) {
        let line = run.map(|r| (&spans[r.span], r.repeat));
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
            (blank, tail.as_str(), u32::MAX)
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
                let value = (n > 1).then(|| n.to_string());
                let new = if let Some(run) = run {
                    scope(&xml, &spans, run.span)?.set(tag, TABLE, repeat, value.as_deref())?
                } else {
                    grid_markup(&bindings, set_attr(tag, repeat, value.as_deref())?)
                };
                out.push_str(&new);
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
        out.push_str(&grid_markup(
            &bindings,
            "<table:table-row><table:table-cell/></table:table-row>".into(),
        ));
    }
    let range = if is_self_closing_span(&xml, root)? {
        let name = super::super::super::start_qname(&xml, root)?;
        out = format!("{}>{out}</{name}>", &xml[root.start..root.tag_end - 2]);
        root.start..root.end
    } else {
        start..end
    };
    splice_sheet(source, vec![(range, super::compact(out)?)], max)
}
