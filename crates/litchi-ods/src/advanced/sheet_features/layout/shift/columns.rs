//! A column edit affects both the layout and the cell runs of each physical row.
//! A move inserts at the original boundary and removes at the source in one splice plan.

use super::{
    Action, Change, Grid, MAX_COLUMNS, Result, Splice, compact, invalid, put_lines, set_attr, sf,
};
use crate::advanced::{Structure, TABLE, audit_structure_package};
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
    audit_structure_package(&package, Structure::Lines { wrapped: true })?;
    let xml = package.content_xml();
    let spans = sf::scan(xml)?;
    let table = sf::select_sheet(xml, &spans, sheet)?;
    let grid = Grid {
        package: &package,
        xml,
        spans: &spans,
        table,
        sheet,
    };
    let (mut edits, inserts) = grid.plan_with_rows(
        Change::Line {
            rows: false,
            action,
        },
        &[],
    )?;
    let refs = edits.len();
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
    let style = match action {
        Action::Insert(at) => inserts.style(at),
        _ => None,
    };
    grid.lines(
        &cols,
        action,
        Runs::Columns(style),
        before,
        refs,
        &mut edits,
    )?;
    let mut remaining = super::uncover::MAX_CONTENT_XML_BYTES;
    for row in sf::row_runs(xml, &spans, table)? {
        let cells = sf::cell_runs(xml, &spans, row.span)?;
        let uncover = inserts.uncover.column_end(&row)?;
        if let (Action::Remove(at), Some(end)) = (action, uncover)
            && super::uncover::rewrite(
                &grid,
                &row,
                &cells,
                &[(at, end, super::MAX_ROWS)],
                Some(at),
                &mut remaining,
                (refs, &mut edits),
            )?
        {
            continue;
        }
        grid.lines(
            &cells,
            action,
            Runs::Cells {
                covered: inserts.covered.column(&row)?,
                uncover: uncover.map(|_| &row),
            },
            spans[row.span].close_start,
            refs,
            &mut edits,
        )?;
    }
    edits.retain(|(r, b)| !r.is_empty() || !b.is_empty());
    if edits.is_empty() {
        return invalid("ODS column edit has no stored target");
    }
    grid.publish(
        source,
        Change::Line {
            rows: false,
            action,
        },
        edits,
        max,
    )
}

pub(super) enum Runs<'a> {
    Rows(&'a super::uncover::Uncover),
    Columns(Option<&'a str>),
    Cells {
        covered: bool,
        uncover: Option<&'a RowRun>,
    },
}

impl Grid<'_> {
    pub(in crate::advanced) fn fragment(
        &self,
        run: &RowRun,
        n: u32,
        repeat: &str,
        mut refs: &[Splice],
        keep_objects: bool,
    ) -> Result<String> {
        let s = &self.spans[run.span];
        let xml = self.xml;
        let mut out = String::new();
        let mut cursor = s.start;
        let mut tag_end = s.tag_end - s.start;
        // Merge the sorted reference edits with the objects omitted
        // from later copies. A changed end marker belongs to its object.
        let removed = sf::drawing::anchor::objects(self.spans, run.span)
            .take(if keep_objects { 0 } else { usize::MAX })
            .map(|obj| obj.start..obj.end);
        for omit in removed.chain(std::iter::once(s.end..s.end)) {
            while let Some((range, bytes)) = refs.first().filter(|(r, _)| r.start < omit.start) {
                out.push_str(&xml[cursor..range.start]);
                if range.start == s.start {
                    tag_end = bytes.len();
                }
                out.push_str(
                    std::str::from_utf8(bytes)
                        .map_err(|_| sf::invalid_error("invalid formula XML"))?,
                );
                cursor = range.end;
                refs = &refs[1..];
            }
            out.push_str(&xml[cursor..omit.start]);
            cursor = omit.end;
            refs = &refs[refs.partition_point(|(r, _)| r.start < omit.end)..];
        }
        if n == run.repeat {
            return Ok(out);
        }
        let tag = set_attr(
            &out[..tag_end],
            repeat,
            (n > 1).then(|| n.to_string()).as_deref(),
        )?;
        Ok(tag + &out[tag_end..])
    }

    pub(super) fn lines(
        &self,
        runs: &[RowRun],
        action: Action,
        kind: Runs<'_>,
        end: usize,
        refs: usize,
        edits: &mut Vec<Splice>,
    ) -> Result<()> {
        let Self { xml, spans, .. } = *self;
        let rows = matches!(kind, Runs::Rows(_));
        let columns = matches!(kind, Runs::Columns(_));
        let blank = match kind {
            Runs::Rows(_) => "",
            Runs::Columns(_) => "<table:table-column/>",
            Runs::Cells { covered: true, .. } => "<table:covered-table-cell/>",
            Runs::Cells { covered: false, .. } => "<table:table-cell/>",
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
        if rows && (cut.is_some_and(|i| i >= total) || put.is_some_and(|i| i > total)) {
            return invalid("ODS line edit exceeds the grid");
        }
        if let Action::Insert(at) = action
            && total >= MAX_COLUMNS
        {
            self.reserve(runs, MAX_COLUMNS - 1, at, edits)?;
        }
        let find = |i: u32| runs.iter().find(|r| i < r.first.saturating_add(r.repeat));
        let fragment =
            |run: &RowRun, n: u32, refs: &[Splice], keep| self.fragment(run, n, repeat, refs, keep);
        let mut data = match kind {
            Runs::Columns(Some(name)) => set_attr(blank, "table:style-name", Some(name))?,
            _ => blank.to_owned(),
        };
        if let Some(r) = cut.and_then(find) {
            let s = &spans[r.span];
            let first = cut == Some(r.first);
            let inner = nested(s, &mut edits[..refs]);
            if put.is_some_and(|i| i >= r.first && i <= r.first.saturating_add(r.repeat)) {
                // Adjacent merges can share a covered run. The extracted
                // cell becomes ordinary even when it stays inside that run.
                if let (
                    Runs::Cells {
                        uncover: Some(row), ..
                    },
                    Action::Move { to, .. },
                ) = (kind, action)
                {
                    let mut remaining = super::uncover::MAX_CONTENT_XML_BYTES;
                    super::uncover::rewrite(
                        self,
                        row,
                        std::slice::from_ref(r),
                        &[(to, to + 1, super::MAX_ROWS)],
                        None,
                        &mut remaining,
                        (refs, edits),
                    )?;
                    return Ok(());
                }
                // A move within identical data can still move its sole object.
                if let Some(at) = action.point(r.first)
                    && at != r.first
                    && sf::drawing::anchor::objects(self.spans, r.span)
                        .next()
                        .is_some()
                {
                    let offset = at - r.first;
                    let text = fragment(r, offset, inner, false)?
                        + &fragment(r, r.repeat - offset, inner, true)?;
                    consume(inner);
                    put_lines(edits, s.start..s.end, text)?;
                }
                return Ok(());
            }
            if let Action::Move { from, .. } = action {
                data = match kind {
                    Runs::Rows(open) if open.end().is_some() => {
                        // Only the extracted copy changes its merge membership.
                        let mut moved = inner.to_vec();
                        let one = RowRun {
                            first: from,
                            repeat: 1,
                            ..*r
                        };
                        open.rows(self, &[one], &mut moved)?;
                        sf::sort_edits(&mut moved);
                        fragment(r, 1, &moved, first)?
                    },
                    Runs::Cells {
                        uncover: Some(_), ..
                    } => super::uncover::ordinary(fragment(r, 1, inner, first)?)?,
                    _ => fragment(r, 1, inner, first)?,
                };
            }
            let replacement = if r.repeat > 1 {
                compact(fragment(r, r.repeat - 1, inner, !first)?)?
            } else {
                if (rows || columns) && s.parent != Some(self.table) && put.is_some() {
                    return invalid("ODS move or removal would cross a line group");
                }
                Vec::new()
            };
            consume(inner);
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
                put_lines(edits, s.start..s.start, data)?;
            } else {
                let n = at - r.first;
                let inner = nested(s, &mut edits[..refs]);
                let mut text = fragment(r, n, inner, true)? + &data;
                let mut end = r.first + r.repeat;
                if matches!(action, Action::Insert(_)) {
                    end = end.min(MAX_COLUMNS - 1);
                }
                if at < end {
                    text.push_str(&fragment(r, end - at, inner, false)?);
                }
                consume(inner);
                put_lines(edits, s.start..s.end, text)?;
            }
        } else {
            if at > total {
                let pad = set_attr(blank, repeat, Some(&(at - total).to_string()))?;
                data.insert_str(0, &pad);
            }
            put_lines(edits, end..end, data)?;
        }
        Ok(())
    }
}

// Fold the changed formula tags into the line that carries them. The
// reference prefix stays sorted even while new line edits are appended.
pub(super) fn nested<'a>(s: &sf::Span, refs: &'a mut [Splice]) -> &'a mut [Splice] {
    let start = refs.partition_point(|(r, _)| r.start < s.start);
    let end = refs.partition_point(|(r, _)| r.start < s.end);
    &mut refs[start..end]
}

pub(super) fn consume(inner: &mut [Splice]) {
    for (r, bytes) in inner {
        r.end = r.start;
        bytes.clear();
    }
}
