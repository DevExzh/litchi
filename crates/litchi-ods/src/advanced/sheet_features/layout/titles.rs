//! The sheet-local Print_Titles expression Excel uses in addition to ODF headers.

use super::super::{
    Span, TABLE, after_rows, attribute, children, column_letters, content, invalid,
    is_self_closing_span, quoted_sheet, select_sheet, set_attr, splice_sheet,
};
use crate::model::names::{Expression, Scope};
use litchi_core::Result;
use std::ops::Range;

const NAME: &str = "Print_Titles";

pub(super) type Axes = [Option<Range<u32>>; 2];

fn bands(xml: &str, span: &Span, sheet: &str) -> Result<Option<Axes>> {
    let value = if span.local == "named-expression" {
        attribute(xml, span, b"table:expression")?
    } else {
        attribute(xml, span, b"table:cell-range-address")?.map(|r| format!("of:=[{r}]"))
    };
    Ok(value.as_deref().and_then(|v| read(sheet, v)))
}

/// Only a whole-axis definition inside its owning sheet is a print title.
pub(in crate::advanced) fn local(xml: &str, spans: &[Span], span: &Span) -> Option<Axes> {
    let is = super::super::is_element;
    if !matches!(span.local.as_str(), "named-expression" | "named-range")
        || span.namespace.as_deref() != Some(TABLE)
        || !attribute(xml, span, b"table:name")
            .ok()??
            .eq_ignore_ascii_case(NAME)
    {
        return None;
    }
    let host = &spans[span.parent?];
    let table = &spans[host.parent?];
    if !is(host, TABLE, "named-expressions") || !is(table, TABLE, "table") {
        return None;
    }
    let sheet = attribute(xml, table, b"table:name").ok()??;
    bands(xml, span, &sheet).ok()?
}

pub(crate) fn set(
    source: &[u8],
    sheet: &str,
    cols: Option<&Range<u32>>,
    rows: Option<&Range<u32>>,
    limit: usize,
) -> Result<Option<Vec<u8>>> {
    if cols.is_some_and(|r| r.is_empty() || r.end > super::MAX_COLUMNS)
        || rows.is_some_and(|r| r.is_empty() || r.end > super::MAX_ROWS)
    {
        return invalid("invalid print title range");
    }
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    let hosts = children(&spans, table, TABLE, "named-expressions");
    let mut existing = None;
    for &host in &hosts {
        for kind in ["named-expression", "named-range"] {
            for i in children(&spans, host, TABLE, kind) {
                if attribute(&xml, &spans[i], b"table:name")?
                    .is_some_and(|n| n.eq_ignore_ascii_case(NAME))
                    && existing.replace(&spans[i]).is_some()
                {
                    return invalid("ambiguous sheet-local Print_Titles definition");
                }
            }
        }
    }
    if let Some(span) = existing {
        let Some([old_cols, old_rows]) = bands(&xml, span, sheet)? else {
            return invalid("the local Print_Titles name is not a whole row or column range");
        };
        if old_cols.as_ref() == cols && old_rows.as_ref() == rows {
            return Ok(None);
        }
    }
    let (base, formula) = expression(sheet, cols, rows);
    let empty = cols.is_none() && rows.is_none();
    let (range, replacement) = match existing {
        None if empty => return Ok(None),
        Some(span) if empty => (removal(&xml, &spans, span), String::new()),
        Some(span) if span.local == "named-expression" => {
            let tag = set_attr(
                &xml[span.start..span.tag_end],
                "table:expression",
                Some(&formula),
            )?;
            let tag = set_attr(&tag, "table:base-cell-address", Some(&base))?;
            (span.start..span.tag_end, tag)
        },
        range => {
            let mut fragment = String::new();
            Expression::new(NAME, formula, Scope::sheet(sheet))?
                .with_base_cell(base)?
                .write_xml(&mut fragment);
            if let Some(span) = range {
                (span.start..span.end, fragment)
            } else if let Some(&host) = hosts.first() {
                let host = &spans[host];
                if is_self_closing_span(&xml, host)? {
                    let name = super::super::super::start_qname(&xml, host)?;
                    let open = &xml[host.start..host.tag_end - 2];
                    (
                        host.start..host.tag_end,
                        format!("{open}>{fragment}</{name}>"),
                    )
                } else {
                    (host.close_start..host.close_start, fragment)
                }
            } else {
                let at = after_rows(&spans, table);
                (
                    at..at,
                    format!("<table:named-expressions>{fragment}</table:named-expressions>"),
                )
            }
        },
    };
    splice_sheet(source, vec![(range, replacement.into_bytes())], limit).map(Some)
}

fn expression(
    sheet: &str,
    cols: Option<&Range<u32>>,
    rows: Option<&Range<u32>>,
) -> (String, String) {
    let quoted = quoted_sheet(sheet);
    let mut parts = Vec::new();
    if let Some(cols) = cols {
        let (first, last) = (column_letters(cols.start), column_letters(cols.end - 1));
        parts.push(format!("[{quoted}.${first}:.${last}]"));
    }
    if let Some(rows) = rows {
        parts.push(format!("[{quoted}.${}:.${}]", rows.start + 1, rows.end));
    }
    let base = format!("{quoted}.$A$1");
    (base, format!("of:={}", parts.join("~")))
}

/// Excel saves the name without the header wrappers. Only recognize its
/// local whole-axis references. A user-defined expression can have this name.
pub(crate) fn read(sheet: &str, formula: &str) -> Option<Axes> {
    let quoted = quoted_sheet(sheet);
    let mut axes = [None, None];
    for part in super::super::split_unquoted(formula.strip_prefix("of:=").unwrap_or(formula), '~') {
        let inner = part.strip_prefix('[')?.strip_suffix(']')?;
        fn line<'a>(part: &'a str, quoted: &str) -> Option<&'a str> {
            let (owner, line) = part.rsplit_once('.')?;
            let owner = owner.trim_start_matches('$');
            (owner.is_empty()
                || owner == quoted
                || owner.strip_prefix('\'').and_then(|v| v.strip_suffix('\'')) == Some(quoted))
            .then(|| line.trim_start_matches('$'))
        }
        let endpoints = super::super::split_unquoted(inner, ':');
        let [a, b] = endpoints.as_slice() else {
            return None;
        };
        let (a, b) = (line(a, &quoted)?, line(b, &quoted)?);
        let row = |n: &str| {
            n.parse::<u32>()
                .ok()?
                .checked_sub(1)
                .filter(|n| *n < super::MAX_ROWS)
        };
        // Excel exports a single band as a rectangle spanning the grid.
        let (axis, range) = if let Some((r, c)) = super::super::cell_of(a) {
            let (end, last) = super::super::cell_of(b)?;
            if c == 0 && last + 1 == super::MAX_COLUMNS {
                (1, r..end + 1)
            } else if r == 0 && end + 1 == super::MAX_ROWS {
                (0, c..last + 1)
            } else {
                return None;
            }
        } else if let Some(start) = row(a) {
            (1, start..row(b)? + 1)
        } else {
            (
                0,
                super::super::column_of(a)?..super::super::column_of(b)? + 1,
            )
        };
        if range.is_empty() || axes[axis].replace(range).is_some() {
            return None;
        }
    }
    Some(axes)
}

/// A container created just for the titles must not remain as an empty
/// named-expression catalog after the last band goes.
pub(super) fn removal(xml: &str, spans: &[Span], span: &Span) -> Range<usize> {
    if let Some(host) = span.parent.map(|p| &spans[p])
        && &xml[host.start..span.start] == "<table:named-expressions>"
        && &xml[span.end..host.end] == "</table:named-expressions>"
    {
        return host.start..host.end;
    }
    span.start..span.end
}

/// A title can disappear with its only row or column. Other names still
/// follow the ordinary rules for deleting a referenced range.
pub(super) fn remove_line(sheet: &str, mut axes: Axes, rows: bool, at: u32) -> Option<String> {
    if axes[usize::from(rows)].take()? != (at..at.checked_add(1)?) {
        return None;
    }
    Some(if axes == [None, None] {
        String::new()
    } else {
        expression(sheet, axes[0].as_ref(), axes[1].as_ref()).1
    })
}

/// Excel writes a single band as a full-grid named range.
pub(super) fn retarget(tag: &str, sheet: &str, axes: &Axes, range: bool) -> Result<String> {
    let [cols, rows] = axes;
    if !range {
        let (_, formula) = expression(sheet, cols.as_ref(), rows.as_ref());
        return set_attr(tag, "table:expression", Some(&formula));
    }
    let sheet = quoted_sheet(sheet);
    let cols = cols.clone().unwrap_or(0..super::MAX_COLUMNS);
    let rows = rows.clone().unwrap_or(0..super::MAX_ROWS);
    let address = format!(
        "{sheet}.${}${}:{sheet}.${}${}",
        column_letters(cols.start),
        rows.start + 1,
        column_letters(cols.end - 1),
        rows.end
    );
    set_attr(tag, "table:cell-range-address", Some(&address))
}

impl super::shift::Grid<'_> {
    /// Replace only the local name inside the copy, leaving the source intact.
    pub(in crate::advanced) fn copied_title(
        &self,
        destination: &str,
    ) -> Result<Option<super::super::Splice>> {
        let table = &self.spans[self.table];
        for span in &self.spans[self.table + 1..] {
            if span.start >= table.end {
                break;
            }
            if span.parent.and_then(|i| self.spans[i].parent) == Some(self.table)
                && let Some(axes) = local(self.xml, self.spans, span)
            {
                let tag = retarget(
                    &self.xml[span.start..span.tag_end],
                    destination,
                    &axes,
                    span.local == "named-range",
                )?;
                let base = format!("{}.$A$1", quoted_sheet(destination));
                let tag = set_attr(&tag, "table:base-cell-address", Some(&base))?;
                return Ok(Some((span.start..span.tag_end, tag.into_bytes())));
            }
        }
        Ok(None)
    }
}
