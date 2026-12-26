//! The sheet-local Print_Titles expression Excel uses in addition to ODF headers.

use super::super::{
    TABLE, after_rows, attribute, children, column_letters, content, invalid, is_self_closing_span,
    quoted_sheet, select_sheet, set_attr, splice_sheet,
};
use crate::model::names::{Expression, Scope};
use litchi_core::Result;
use std::ops::Range;

const NAME: &str = "Print_Titles";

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
        let value = if span.local == "named-expression" {
            attribute(&xml, span, b"table:expression")?
        } else {
            attribute(&xml, span, b"table:cell-range-address")?.map(|r| format!("of:=[{r}]"))
        };
        if value.as_deref().and_then(|v| read(sheet, v)).is_none() {
            return invalid("the local Print_Titles name is not a whole row or column range");
        }
    }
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
    let formula = format!("of:={}", parts.join("~"));
    let (range, replacement) = match existing {
        None if parts.is_empty() => return Ok(None),
        Some(span) if parts.is_empty() => (span.start..span.end, String::new()),
        Some(span) if span.local == "named-expression" => {
            if attribute(&xml, span, b"table:expression")?.as_ref() == Some(&formula)
                && attribute(&xml, span, b"table:base-cell-address")?.as_ref() == Some(&base)
            {
                return Ok(None);
            }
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

/// Excel saves the name without the header wrappers. Only recognize its
/// local whole-axis references. A user-defined expression can have this name.
pub(crate) fn read(sheet: &str, formula: &str) -> Option<[Option<Range<u32>>; 2]> {
    let quoted = quoted_sheet(sheet);
    let mut axes = [None, None];
    for part in super::super::split_unquoted(formula.strip_prefix("of:=")?, '~') {
        let inner = part.strip_prefix('[')?.strip_suffix(']')?;
        fn line<'a>(part: &'a str, quoted: &str) -> Option<&'a str> {
            let (owner, line) = part.rsplit_once('.')?;
            let owner = owner.trim_start_matches('$');
            (owner.is_empty() || owner == quoted).then(|| line.trim_start_matches('$'))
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
        let (axis, range) = if let Some(start) = row(a) {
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
