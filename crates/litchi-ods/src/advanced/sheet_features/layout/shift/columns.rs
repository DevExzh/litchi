//! A column edit affects both the layout and the cell runs of each physical row.
//! A move inserts at the original boundary and removes at the source in one splice plan.

use super::{
    Action, Change, Grid, MAX_COLUMNS, Result, Splice, compact, invalid, set_attr, sf, splice_sheet,
};
use crate::advanced::{TABLE, audit_logical_row_package};
use sf::RowRun;

pub(crate) fn column(source: &[u8], sheet: &str, action: Action, max: usize) -> Result<Vec<u8>> {
    let valid = match action {
        Action::Insert(at) | Action::Remove(at) => at < MAX_COLUMNS,
        Action::Move { from, to } => from < MAX_COLUMNS && to < MAX_COLUMNS,
    };
    if !valid {
        return invalid("ODS column edit exceeds the grid");
    }
    let package = sf::Archive::from_bytes(source.to_vec())?;
    audit_logical_row_package(&package, true)?;
    let xml = package.content_xml();
    let spans = sf::scan(xml)?;
    let table = sf::select_sheet(xml, &spans, sheet)?;
    let grid = Grid {
        xml,
        spans: &spans,
        table,
        sheet,
    };
    let mut edits = grid.plan(Change::Line {
        rows: false,
        action,
    })?;
    let cols = sf::column_runs(xml, &spans, table)?;
    let before = spans
        .iter()
        .find(|s| {
            s.parent == Some(table)
                && s.namespace.as_deref() == Some(TABLE)
                && matches!(
                    s.local.as_str(),
                    "table-row" | "table-header-rows" | "table-row-group" | "table-rows"
                )
        })
        .map_or(spans[table].close_start, |s| s.start);
    grid.lines(&cols, action, Runs::Columns, before, &mut edits)?;
    for row in sf::row_runs(xml, &spans, table)? {
        let cells = sf::cell_runs(xml, &spans, row.span)?;
        grid.lines(
            &cells,
            action,
            Runs::Cells,
            spans[row.span].close_start,
            &mut edits,
        )?;
    }
    if edits.is_empty() {
        return invalid("ODS column edit has no stored target");
    }
    splice_sheet(source, edits, max)
}

pub(super) enum Runs {
    Rows,
    Columns,
    Cells,
}

impl Grid<'_> {
    pub(super) fn lines(
        &self,
        runs: &[RowRun],
        action: Action,
        kind: Runs,
        end: usize,
        edits: &mut Vec<Splice>,
    ) -> Result<()> {
        let Self { xml, spans, .. } = *self;
        let rows = matches!(kind, Runs::Rows);
        let columns = matches!(kind, Runs::Columns);
        let blank = match kind {
            Runs::Rows => "",
            Runs::Columns => "<table:table-column/>",
            Runs::Cells => "<table:table-cell/>",
        };
        let repeat = if rows {
            "table:number-rows-repeated"
        } else {
            "table:number-columns-repeated"
        };
        let total = runs.last().map_or(0, |r| r.first.saturating_add(r.repeat));
        let (cut, put) = match action {
            Action::Insert(at) => (None, Some(at)),
            Action::Remove(at) => (Some(at), None),
            Action::Move { from, to } => {
                (Some(from), Some(to.saturating_add(u32::from(to > from))))
            },
        };
        if rows && (cut.is_some_and(|i| i >= total) || put.is_some_and(|i| i > total))
            || !rows && matches!(action, Action::Insert(_)) && total >= MAX_COLUMNS
        {
            return invalid("ODS line edit exceeds the grid");
        }
        let find = |i: u32| runs.iter().find(|r| i < r.first.saturating_add(r.repeat));
        let fragment = |run: &RowRun, n: u32| -> Result<String> {
            let s = &spans[run.span];
            if n == run.repeat {
                return Ok(xml[s.start..s.end].to_owned());
            }
            let tag = set_attr(
                &xml[s.start..s.tag_end],
                repeat,
                (n > 1).then(|| n.to_string()).as_deref(),
            )?;
            Ok(tag + &xml[s.tag_end..s.end])
        };
        let mut data = blank.to_owned();
        if let Some(r) = cut.and_then(find) {
            let s = &spans[r.span];
            if put.is_some_and(|i| i >= r.first && i <= r.first.saturating_add(r.repeat)) {
                return Ok(());
            }
            if put.is_some() {
                data = fragment(r, 1)?;
            }
            let replacement = if r.repeat > 1 {
                compact(fragment(r, r.repeat - 1)?)?
            } else {
                if (rows || columns) && s.parent != Some(self.table) && put.is_some() {
                    return invalid("ODS move or removal would cross a line group");
                }
                Vec::new()
            };
            let range = if columns && r.repeat == 1 && put.is_none() && s.parent != Some(self.table)
            {
                sf::physical_line(
                    xml,
                    spans,
                    self.table,
                    runs.partition_point(|x| x.first < r.first),
                    false,
                )?
            } else {
                s.start..s.end
            };
            edits.push((range, replacement));
        } else if !columns && put.is_none_or(|i| i >= total) {
            return Ok(());
        }
        let Some(at) = put else {
            return Ok(());
        };
        if let Some(r) = find(at) {
            let s = &spans[r.span];
            if at == r.first {
                edits.push((s.start..s.start, compact(data)?));
            } else {
                let n = at - r.first;
                let text = fragment(r, n)? + &data + &fragment(r, r.repeat - n)?;
                edits.push((s.start..s.end, compact(text)?));
            }
        } else {
            if at > total {
                let pad = set_attr(blank, repeat, Some(&(at - total).to_string()))?;
                data.insert_str(0, &pad);
            }
            edits.push((end..end, compact(data)?));
        }
        Ok(())
    }
}
