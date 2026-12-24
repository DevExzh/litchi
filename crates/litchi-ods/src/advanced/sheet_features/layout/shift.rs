//! Plan database and range changes against the original worksheet spans.
//! Publish the plan together with the affected row, column or sheet.

use super::super::{after_rows, invalid, row_runs, set_attr, splice_sheet, tag_parts};
use crate::advanced::{
    LogicalRowOperation, OFFICE, Result, Span, TABLE, sheet_copy_element_supported,
};
use crate::advanced::{
    SheetCopyNamespace, includes_name, sheet_copy_attribute_supported, sheet_copy_namespace,
};
use crate::worksheet::codec::write_rows_bounded;

mod columns;
mod database;
mod insert;
mod references;
use references::Origin;

use super::compact;
use crate::advanced::sheet_features::{self as sf, MAX_COLUMNS, MAX_ROWS, Splice};
use crate::document::ColumnEdit as Action;

#[derive(Clone, Copy)]
pub(in crate::advanced) enum Change<'a> {
    Line { rows: bool, action: Action },
    InsertRows(&'a [u32]),
    Rename(&'a str),
    Reorder,
    Drop,
    Copy(&'a str),
}

impl Change<'_> {
    fn rows(self) -> Option<bool> {
        match self {
            Self::Line { rows, .. } => Some(rows),
            Self::InsertRows(_) => Some(true),
            _ => None,
        }
    }

    fn range(self, lo: u32, hi: u32) -> Option<(u32, u32)> {
        match self {
            Self::InsertRows(at) => {
                let offset = |n| {
                    u32::try_from(at.partition_point(|&row| row <= n))
                        .ok()
                        .and_then(|count| n.checked_add(count))
                };
                Some((offset(lo)?, offset(hi)?))
            },
            Self::Line { action, .. } => action.range(lo, hi),
            _ => Some((lo, hi)),
        }
    }
}

impl Action {
    fn point(self, n: u32) -> Option<u32> {
        match self {
            Self::Insert(at) if at <= n => n.checked_add(1),
            Self::Remove(at) if n == at => None,
            Self::Remove(at) if n > at => Some(n - 1),
            Self::Move { from, to } if n == from => Some(to),
            Self::Move { from, to } if from < n && n <= to => Some(n - 1),
            Self::Move { from, to } if to <= n && n < from => Some(n + 1),
            _ => Some(n),
        }
    }

    fn range(self, lo: u32, hi: u32) -> Option<(u32, u32)> {
        match self {
            Self::Remove(at) if lo == hi && lo == at => None,
            Self::Remove(at) => Some((lo - u32::from(at < lo), hi - u32::from(at <= hi))),
            Self::Insert(_) => Some((self.point(lo)?, self.point(hi)?)),
            Self::Move { from, to } if lo == hi && lo == from => Some((to, to)),
            Self::Move { from, to } if (lo..=hi).contains(&from) && (lo..=hi).contains(&to) => {
                Some((lo, hi))
            },
            Self::Move { from, to } => {
                let (a, b) = Self::Remove(from).range(lo, hi)?;
                Self::Insert(to).range(a, b)
            },
        }
    }
}

pub(in crate::advanced) struct Grid<'a> {
    pub(in crate::advanced) xml: &'a str,
    pub(in crate::advanced) spans: &'a [Span],
    pub(in crate::advanced) table: usize,
    pub(in crate::advanced) sheet: &'a str,
}

impl Grid<'_> {
    #[inline(never)]
    pub(in crate::advanced) fn plan(&self, change: Change<'_>) -> Result<Vec<Splice>> {
        let Self {
            xml, spans, table, ..
        } = *self;
        let mut edits = Vec::new();
        self.databases(change, &mut edits)?;
        if matches!(change, Change::Drop) {
            return Ok(edits);
        }
        let parent = spans[table]
            .parent
            .ok_or_else(|| super::invalid_error("missing spreadsheet"))?;
        let mut database_end = 0;
        let mut row = 0u32;
        let mut column = 0u32;
        let mut deleted_row = false;
        for s in spans {
            if s.start >= spans[parent].end {
                break;
            }
            let map = sf::is_element(s, sf::STYLE, "map")
                && s.parent
                    .and_then(|p| spans[p].parent)
                    .is_some_and(|p| sf::is_element(&spans[p], OFFICE, "automatic-styles"));
            if s.start <= spans[parent].start && !map {
                continue;
            }
            if s.start < database_end {
                continue;
            }
            if sf::is_element(s, TABLE, "database-ranges") && s.parent == Some(parent) {
                database_end = s.end;
                continue;
            }
            if s.namespace.as_deref() == Some(TABLE)
                && includes_name(
                    b"calculation-settings iteration named-expressions null-date",
                    s.local.as_bytes(),
                )
                || s.namespace.as_deref() == Some(OFFICE)
                    && s.local == "forms"
                    && s.tag_end == s.end
            {
                continue;
            }
            let selected = spans[table].start <= s.start && s.start < spans[table].end;
            let validation = s.namespace.as_deref() == Some(TABLE)
                && includes_name(
                    b"content-validations content-validation help-message error-message",
                    s.local.as_bytes(),
                );
            let conditional = s.namespace.as_deref() == Some(sf::CALCEXT)
                && includes_name(
                    b"conditional-formats conditional-format condition",
                    s.local.as_bytes(),
                );
            let named = sf::is_element(s, TABLE, "named-range")
                || sf::is_element(s, TABLE, "named-expression");
            if !sheet_copy_element_supported(s) && !named && !map && !validation && !conditional {
                return invalid(format!("ODS structural edit cannot update '{}'", s.local));
            }
            let mut tag = None;
            let original = &xml[s.start..s.tag_end];
            let attrs = tag_parts(original)?.1;
            let attr = |name: &str| {
                attrs
                    .iter()
                    .find(|(k, _)| k == name)
                    .map(|(_, v)| v.as_str())
            };
            let mut deleted = false;
            if selected
                && let Change::Line {
                    rows,
                    action: Action::Remove(at),
                } = change
            {
                let advance = |n: &mut u32, key: &str| {
                    let count = attr(key).and_then(|v| v.parse().ok()).unwrap_or(1);
                    let gone = *n == at && count == 1;
                    *n = n.saturating_add(count);
                    gone
                };
                if s.local == "table-row" {
                    deleted_row = rows && advance(&mut row, "table:number-rows-repeated");
                    column = 0;
                } else if matches!(s.local.as_str(), "table-cell" | "covered-table-cell") {
                    deleted = deleted_row
                        || !rows && advance(&mut column, "table:number-columns-repeated");
                }
            }
            let mut origin = Origin {
                local: selected,
                fixed_offsets: named,
            };
            if map || validation || conditional || named {
                let base = attrs
                    .iter()
                    .find(|(k, _)| k.ends_with(":base-cell-address"))
                    .and_then(|(_, v)| sf::address_cell(v));
                if let Some((owner, (r, c))) = base {
                    if let Some(name) = owner {
                        origin.local = name.eq_ignore_ascii_case(self.sheet);
                    }
                    if let Change::Line { rows, action } = change {
                        let at = if rows { r } else { c };
                        // A rule anchored at a deleted or moved line still applies
                        // to the survivors, with the same relative offsets.
                        origin.fixed_offsets |= origin.local
                            && (matches!(action, Action::Move { .. })
                                || action == Action::Remove(at));
                    }
                }
            }
            for (key, value) in attrs {
                if !(key == "table:name" && s.start == spans[table].start) && movable(&key, s) {
                    continue;
                }
                let new = match key.as_str() {
                    "table:name" if s.start == spans[table].start => match change {
                        Change::Rename(name) => name.to_owned(),
                        _ => continue,
                    },
                    "table:name" if named || validation => continue,
                    "style:apply-style-name" if map => continue,
                    "table:formula" if deleted => continue,
                    "table:content-validation-name" => continue,
                    _ if validation && includes_name(
                        b"table:allow-empty-cell table:display-list table:title table:message-type table:display",
                        key.as_bytes(),
                    ) => continue,
                    "calcext:apply-style-name" if conditional => continue,
                    "calcext:base-cell-address" | "table:base-cell-address" | "style:base-cell-address" => {
                        if origin.fixed_offsets && change.rows().is_some(){ continue; }
                        self.addresses(&value, change, origin, true)?
                    },
                    "calcext:target-range-address" | "table:print-ranges" | "table:cell-range-address" => {
                        if selected && matches!(change, Change::Copy(_)) {
                            return invalid(format!("ODS sheet copy cannot retarget '{key}'"));
                        }
                        self.addresses(&value, change, origin, false)?
                    },
                    "table:formula" | "table:condition" | "calcext:value" | "style:condition" | "table:expression" => {
                        self.formula(&value, change, origin)?
                    },
                    _ if key.ends_with("-spanned")
                        && (!selected || change.rows().is_none()) =>
                    {
                        continue;
                    },
                    _ => return invalid(format!("ODS structural edit cannot update '{key}'")),
                };
                if new != value {
                    tag = Some(database::replace(
                        tag.as_deref().unwrap_or(original),
                        &key,
                        &new,
                    )?);
                }
            }
            if let Some(tag) = tag {
                edits.push((s.start..s.tag_end, tag.into_bytes()));
            }
        }
        sf::sort_edits(&mut edits);
        Ok(edits)
    }
}

pub(crate) use columns::column;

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
    name: &str,
    operations: &[LogicalRowOperation],
    max: usize,
) -> Result<Vec<u8>> {
    let grid = Grid {
        xml,
        spans,
        table,
        sheet: name,
    };
    if operations.len() > 1 {
        return insert::batch(source, &grid, operations, max);
    }
    let (index, insert) = match operations {
        [LogicalRowOperation::Move { at, count: 1, to }] => {
            let action = Action::Move {
                from: u32::try_from(*at).unwrap_or(u32::MAX),
                to: u32::try_from(*to).unwrap_or(u32::MAX),
            };
            let mut edits = grid.plan(Change::Line { rows: true, action })?;
            grid.lines(
                &row_runs(xml, spans, table)?,
                action,
                columns::Runs::Rows,
                after_rows(spans, table),
                edits.len(),
                &mut edits,
            )?;
            edits.retain(|(r, b)| !r.is_empty() || !b.is_empty());
            return splice_sheet(source, edits, max);
        },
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
    let rows = row_runs(xml, spans, table)?;
    let at = u32::try_from(index).map_err(|_| super::invalid_error("invalid row position"))?;
    let action = if insert.is_some() {
        Action::Insert(at)
    } else {
        Action::Remove(at)
    };
    let mut edits = grid.plan(Change::Line { rows: true, action })?;
    if !edits.is_empty()
        && matches!(operations,[LogicalRowOperation::Insert{rows,..}] if !matches!(rows.as_slice(), [r] if r.repeat()==1))
    {
        return invalid("ODS range updates require a single logical row insertion");
    }
    let total = rows.last().map_or(0, |r| r.first.saturating_add(r.repeat));
    // A database may extend far beyond the last materialized row.
    if at >= total && (at > total || insert.is_none()) {
        if edits.is_empty() || at >= MAX_ROWS {
            return invalid("invalid row position");
        }
        if insert.is_none() {
            return splice_sheet(source, edits, max);
        }
    }
    if let Some(data) = &insert
        && data == &sf::row_markup(1, &[], "", None)
        && let Some(prev) = rows.iter().find(|r| r.first.saturating_add(r.repeat) == at)
        && let s = &spans[prev.span]
        && prev.repeat < MAX_ROWS
        && s.parent == Some(table)
        && &xml[s.tag_end..s.end] == "<table:table-cell/></table:table-row>"
        && set_attr(&xml[s.start..s.tag_end], "table:number-rows-repeated", None)?
            == "<table:table-row>"
    {
        let tag = set_attr(
            &xml[s.start..s.tag_end],
            "table:number-rows-repeated",
            Some(&(prev.repeat + 1).to_string()),
        )?;
        edits.push((s.start..s.tag_end, tag.into_bytes()));
        return splice_sheet(source, edits, max);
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
        let inner = columns::nested(s, &mut edits);
        let repeat = |n| grid.fragment(run, n, "table:number-rows-repeated", inner);
        if let Some(mut data) = insert {
            if sf::attribute(xml, s, b"table:visibility")?.as_deref() == Some("filter")
                && data == sf::row_markup(1, &[], "", None)
            {
                data = data.replacen(
                    "<table:table-row>",
                    r#"<table:table-row table:visibility="filter">"#,
                    1,
                );
            }
            if run.repeat < MAX_ROWS && data == repeat(1)? {
                markup = repeat(run.repeat + 1)?;
                columns::consume(inner);
                s.start..s.end
            } else if at == run.first {
                markup = data;
                start..start
            } else {
                markup = repeat(at - run.first)?;
                markup.push_str(&data);
                markup.push_str(&repeat(run.repeat - (at - run.first))?);
                columns::consume(inner);
                s.start..s.end
            }
        } else if run.repeat > 1 {
            markup = repeat(run.repeat - 1)?;
            columns::consume(inner);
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
        if at > total {
            markup.insert_str(0, &sf::row_markup(at - total, &[], "", None));
        }
        if sheet.tag_end == sheet.end {
            markup.insert_str(0, "<table:table-column/>");
        }
        let edit = super::super::drawing::insert(xml, sheet, pos, markup)?;
        edits.push(edit);
        return splice_sheet(source, edits, max);
    };
    edits.retain(|(r, b)| !r.is_empty() || !b.is_empty());
    edits.push((range, compact(markup)?));
    splice_sheet(source, edits, max)
}
