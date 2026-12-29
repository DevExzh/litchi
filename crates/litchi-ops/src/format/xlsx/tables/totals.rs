//! Column totals follow the same order as the table's headings.
use super::{invalid, part_edit_options, unsupported};
use crate::{Code, Error, Props, Result};
use litchi_xlsx::{Package, Table, TotalsRowFunction};

pub(crate) fn labels(table: &Table) -> Option<String> {
    if !table.columns.iter().any(|c| c.totals_row_label.is_some()) {
        return None;
    }
    let mut result = String::new();
    for (i, c) in table.columns.iter().enumerate() {
        if i > 0 {
            result.push(',');
        }
        for ch in c.total_label().ok()?.unwrap_or_default().chars() {
            if matches!(ch, ',' | '\\') {
                result.push('\\');
            }
            result.push(ch);
        }
    }
    Some(result)
}

pub(in crate::format::xlsx) fn value(
    table: &Table,
    index: usize,
) -> Option<crate::node::Value<'_>> {
    if table.totals_row_count != Some(1) || table.totals_row_shown == Some(false) {
        return None;
    }
    let text = match index {
        13 => table
            .columns
            .iter()
            .map(|c| c.totals_row_function.map_or("none", |f| f.as_str()))
            .collect::<Vec<_>>()
            .join(","),
        14 => labels(table)?,
        _ => return None,
    };
    Some(crate::node::Value::Text(text.into()))
}

pub(super) fn parse_labels(key: &str, text: &str, width: usize) -> Result<Vec<String>> {
    let mut values = Vec::new();
    let mut chars = text.chars().peekable();
    loop {
        if values.len() == width {
            return Err(invalid(key, "too many labels for the table width"));
        }
        let mut value = String::new();
        let mut more = false;
        while let Some(ch) = chars.next() {
            match ch {
                ',' => {
                    more = true;
                    break;
                },
                '\\' if matches!(chars.peek(), Some(',' | '\\')) => {
                    value.push(chars.next().unwrap_or(ch))
                },
                _ => value.push(ch),
            }
        }
        if value.encode_utf16().count() > 255 || value.contains('\0') {
            return Err(invalid(
                key,
                "a totals label needs at most 255 characters and no NUL",
            ));
        }
        values.push(value);
        if !more {
            break;
        }
    }
    values.resize(width, String::new());
    Ok(values)
}

pub(in crate::format::xlsx) fn slot(name: &str) -> Option<usize> {
    if name.eq_ignore_ascii_case("totalsRowFunction") {
        return Some(0);
    }
    let key = super::canonical(name);
    super::PROPS[13..]
        .iter()
        .position(|p| p.name.eq_ignore_ascii_case(key))
}

#[cold]
pub(in crate::format::xlsx) fn apply(
    base: &Package,
    at: (usize, usize),
    before: &Table,
    showing: bool,
    props: &Props<'_>,
    limit: usize,
) -> Result<Option<litchi_xlsx::sheet::settings::Commit>> {
    let width = before.columns.len();
    let mut keys = [None; 2];
    let mut labels = None;
    let mut functions = None;
    for (k, v) in props.iter() {
        let name = k.as_str();
        let Some(i) = slot(name) else { continue };
        if keys[i].replace(name).is_some() {
            return Err(
                Error::new(Code::InvalidArgument, "assign a totals property only once")
                    .with_property_wire(name),
            );
        }
        let text = v
            .as_text()
            .ok_or_else(|| invalid(name, "expected totals text"))?;
        if i == 1 {
            labels = Some(parse_labels(name, text, width)?);
        } else {
            functions = Some(parse_functions(name, text, width)?);
        }
    }
    let mut restoring = None;
    if showing
        && before
            .columns
            .iter()
            .any(|c| c.totals_row_label.is_some() || c.totals_row_function.is_some())
    {
        restoring = props
            .iter()
            .map(|(key, _)| key.as_str())
            .find(|name| super::canonical(name).eq_ignore_ascii_case("totalRow"));
        functions.get_or_insert_with(|| {
            before
                .columns
                .iter()
                .map(|c| c.totals_row_function)
                .collect()
        });
        if labels.is_none() {
            labels = Some(
                before
                    .columns
                    .iter()
                    .map(|c| c.total_label().map(Option::unwrap_or_default))
                    .collect::<litchi_xlsx::Result<_>>()?,
            );
        }
    }
    let Some(key) = keys[1].or(keys[0]).or(restoring) else {
        return Ok(None);
    };
    base.set_table_totals(
        at.0,
        at.1,
        functions.as_deref(),
        labels.as_deref(),
        part_edit_options(base, limit),
    )
    .map(Some)
    .map_err(|e| match e {
        litchi_xlsx::Error::TableTotalOccupied { key: blocked, .. } => {
            let slot = usize::from(blocked == "totalLabel");
            unsupported(keys[slot].unwrap_or(key), &e.to_string())
        },
        litchi_xlsx::Error::Refused(r) if r.operation() == "table_total" => {
            unsupported(keys[0].unwrap_or(key), r.reason())
        },
        litchi_xlsx::Error::Refused(_)
        | litchi_xlsx::Error::Unsupported { .. }
        | litchi_xlsx::Error::EditBlocked { .. } => unsupported(key, &e.to_string()),
        e => Error::from(e).with_property_wire(key),
    })
}

pub(super) fn parse_functions(
    key: &str,
    text: &str,
    width: usize,
) -> Result<Vec<Option<TotalsRowFunction>>> {
    let mut list = Vec::new();
    for token in text.split(',') {
        if list.len() >= width {
            return Err(invalid(key, "too many functions for the table width"));
        }
        list.push(match token.trim() {
            "none" => None,
            v => Some(
                TotalsRowFunction::parse(v)
                    .ok_or_else(|| invalid(key, "unknown table totals function"))?,
            ),
        });
    }
    list.resize(width, None);
    Ok(list)
}
