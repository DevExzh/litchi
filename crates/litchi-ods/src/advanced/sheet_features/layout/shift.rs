//! Plan database and range changes against the original worksheet spans.
//! Publish the plan together with the affected row, column or sheet.

use super::super::{after_rows, invalid, row_runs, set_attr, splice_sheet, tag_parts};
use crate::advanced::{
    LogicalRowOperation, OFFICE, Result, Span, TABLE, sheet_copy_element_supported,
};
use crate::advanced::{SheetCopyNamespace, sheet_copy_attribute_supported, sheet_copy_namespace};
use crate::worksheet::codec::write_rows_bounded;

mod columns;
mod database;

use super::compact;
use crate::advanced::sheet_features::{self as sf, MAX_COLUMNS, MAX_ROWS, Splice};
use crate::document::ColumnEdit as Action;

#[derive(Clone, Copy)]
pub(in crate::advanced) enum Change<'a> {
    Line { rows: bool, action: Action },
    Rename(&'a str),
    Reorder,
    Drop,
    Copy(&'a str),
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
        for s in &spans[parent + 1..] {
            if s.start >= spans[parent].end {
                break;
            }
            if s.start < database_end {
                continue;
            }
            if sf::is_element(s, TABLE, "database-ranges") && s.parent == Some(parent) {
                database_end = s.end;
                continue;
            }
            if s.namespace.as_deref() == Some(TABLE)
                && matches!(
                    s.local.as_str(),
                    "calculation-settings" | "iteration" | "named-expressions" | "null-date"
                )
                || s.namespace.as_deref() == Some(OFFICE)
                    && s.local == "forms"
                    && s.tag_end == s.end
            {
                continue;
            }
            let selected = spans[table].start <= s.start && s.start < spans[table].end;
            let validation = s.namespace.as_deref() == Some(TABLE)
                && matches!(
                    s.local.as_str(),
                    "content-validations" | "content-validation" | "help-message" | "error-message"
                );
            let conditional = s.namespace.as_deref() == Some(sf::CALCEXT)
                && matches!(
                    s.local.as_str(),
                    "conditional-formats" | "conditional-format" | "condition"
                );
            if !sheet_copy_element_supported(s)
                && !sf::is_element(s, TABLE, "named-range")
                && !validation
                && !conditional
            {
                return invalid(format!("ODS structural edit cannot update '{}'", s.local));
            }
            let mut tag = None;
            let original = &xml[s.start..s.tag_end];
            for (key, value) in tag_parts(original)?.1 {
                let new = match key.as_str() {
                    "table:name" if s.start == spans[table].start => match change {
                        Change::Rename(name) => name.to_owned(),
                        _ => continue,
                    },
                    "table:name" if s.local == "named-range" || validation => continue,
                    "table:content-validation-name" => continue,
                    "table:allow-empty-cell"
                    | "table:display-list"
                    | "table:title"
                    | "table:message-type"
                    | "table:display"
                        if validation =>
                    {
                        continue;
                    },
                    "calcext:apply-style-name" if conditional => continue,
                    "calcext:target-range-address"
                    | "calcext:base-cell-address"
                    | "table:print-ranges"
                    | "table:cell-range-address"
                    | "table:base-cell-address" => {
                        if selected && matches!(change, Change::Copy(_)) {
                            return invalid("ODS sheet copy cannot retarget print ranges");
                        }
                        self.addresses(&value, change, selected)?
                    },
                    "table:condition" if value.contains("[.") => {
                        return invalid("ODS relative validation formula requires its base cell");
                    },
                    "table:formula" | "table:condition" | "calcext:value" => {
                        self.formula(&value, change, selected)?
                    },
                    _ if movable(&key, s) => continue,
                    _ if key.ends_with("-spanned")
                        && (!selected || !matches!(change, Change::Line { .. })) =>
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
        Ok(edits)
    }

    fn addresses(&self, value: &str, change: Change<'_>, local: bool) -> Result<String> {
        let mut out = String::new();
        for addr in sf::split_unquoted(value, ' ') {
            if !out.is_empty() {
                out.push(' ');
            }
            if addr.is_empty() {
                continue;
            }
            let parts = sf::split_unquoted(&addr, ':');
            let Some((owner, mut r)) = sf::parse_address(&addr) else {
                return invalid("unsupported ODS range address");
            };
            if parts.len() > 2
                || parts
                    .get(1)
                    .and_then(|p| sf::address_cell(p)?.0)
                    .is_some_and(|n| Some(&n) != owner.as_ref())
            {
                return invalid("unsupported ODS cross-sheet range endpoints");
            }
            if !owner
                .as_deref()
                .map_or(local, |name| name.eq_ignore_ascii_case(self.sheet))
            {
                out.push_str(&addr);
                continue;
            }
            if let Change::Line { rows, action } = change {
                let (a, b) = if rows {
                    (&mut r.0, &mut r.2)
                } else {
                    (&mut r.1, &mut r.3)
                };
                let Some(pair) = action.range(*a, *b) else {
                    return invalid("ODS edit would delete a referenced range");
                };
                if pair.1 >= if rows { MAX_ROWS } else { MAX_COLUMNS } {
                    return invalid("ODS range would exceed the grid");
                }
                if pair == (*a, *b) {
                    out.push_str(&addr);
                    continue;
                }
                (*a, *b) = pair;
                if let Some((_, (row, col))) = sf::address_cell(&parts[0]) {
                    if row > r.0 {
                        std::mem::swap(&mut r.0, &mut r.2);
                    }
                    if col > r.1 {
                        std::mem::swap(&mut r.1, &mut r.3);
                    }
                }
                for (i, part) in parts.iter().enumerate() {
                    if i > 0 {
                        out.push(':');
                    }
                    let (prefix, cell) = part
                        .rsplit_once('.')
                        .map_or(("", part.as_str()), |(p, c)| (&part[..p.len() + 1], c));
                    out.push_str(prefix);
                    if cell.starts_with('$') {
                        out.push('$');
                    }
                    out.push_str(&sf::column_letters(if i == 0 { r.1 } else { r.3 }));
                    if cell.trim_start_matches('$').contains('$') {
                        out.push('$');
                    }
                    out.push_str(&(1 + if i == 0 { r.0 } else { r.2 }).to_string());
                }
            } else if let Change::Rename(name) = change {
                for (i, part) in parts.iter().enumerate() {
                    if i > 0 {
                        out.push(':');
                    }
                    if let Some((sheet, cell)) = part.rsplit_once('.')
                        && !sheet.is_empty()
                    {
                        if sheet.starts_with('$') {
                            out.push('$');
                        }
                        out.push_str(&sf::quoted_sheet(name));
                        out.push('.');
                        out.push_str(cell);
                    } else {
                        out.push_str(part);
                    }
                }
            } else {
                out.push_str(&addr);
            }
        }
        Ok(out)
    }

    fn formula(&self, value: &str, change: Change<'_>, local: bool) -> Result<String> {
        if !matches!(change, Change::Line { .. } | Change::Rename(_)) {
            return Ok(value.to_owned());
        }
        let mut out = String::new();
        let mut rest = value;
        while !rest.is_empty() {
            let idx = rest.find(['"', '[']).unwrap_or(rest.len());
            // Direct CLI assignments can also contain unbracketed A1 references.
            // Parse only outside OpenFormula references and string literals.
            let plain = &rest[..idx];
            if plain.bytes().any(|b| b.is_ascii_digit()) {
                let chars: Vec<_> = plain.chars().collect();
                let mut i = 0;
                while i < chars.len() {
                    let c = chars[i];
                    if (c.is_ascii_alphabetic() || matches!(c, '$' | '\''))
                        && (i == 0
                            || !(chars[i - 1].is_alphanumeric()
                                || matches!(chars[i - 1], '.' | '_' | '$')))
                        && let Some((len, token)) = sf::reference_at(&chars[i..])
                    {
                        let old = &token[1..token.len() - 1];
                        let new = self.addresses(old, change, local)?;
                        if new == old {
                            out.extend(&chars[i..i + len]);
                        } else {
                            out.push_str(&sf::odff_reference(&new));
                        }
                        i += len;
                    } else {
                        out.push(c);
                        i += 1;
                    }
                }
            } else {
                out.push_str(plain);
            }
            if idx == rest.len() {
                break;
            }
            out.push(char::from(rest.as_bytes()[idx]));
            let quoted = rest.as_bytes()[idx] == b'"';
            rest = &rest[idx + 1..];
            let end = if quoted { '"' } else { ']' };
            let Some((text, tail)) = rest.split_once(end) else {
                return invalid("unsupported ODS formula reference");
            };
            if quoted {
                out.push_str(text);
            } else {
                out.push_str(&self.addresses(text, change, local)?);
            }
            out.push(end);
            rest = tail;
        }
        Ok(out)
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
                &mut edits,
            )?;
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
        let repeat = |n: u32| -> Result<String> {
            let tag = set_attr(
                &xml[s.start..s.tag_end],
                "table:number-rows-repeated",
                (n > 1).then(|| n.to_string()).as_deref(),
            )?;
            Ok(tag + &xml[s.tag_end..s.end])
        };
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
                s.start..s.end
            } else if at == run.first {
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
    edits.push((range, compact(markup)?));
    splice_sheet(source, edits, max)
}
