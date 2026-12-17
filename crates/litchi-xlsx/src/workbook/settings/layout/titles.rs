//! Only the text of a simple sheet-local Print_Titles formula is replaceable.

use super::{Edits, Result, SheetLayout, ambiguous, guard, splice};
use crate::raw::{
    Catalog,
    namespace::{SPREADSHEETML_NAMESPACE, STRICT_SPREADSHEETML_NAMESPACE},
};
use litchi_core::xml::{ReaderOrigin, escape_xml};
use litchi_sheet::{Column, Row};
use quick_xml::{
    NsReader,
    events::Event,
    name::{Namespace, ResolveResult},
};
use std::collections::BTreeSet;

pub(super) const NAME: &str = "_xlnm.Print_Titles";

fn row(text: &str) -> Option<Row> {
    let value = text.strip_prefix('$').unwrap_or(text);
    if !value.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    Row::new(value.parse::<u32>().ok()?.checked_sub(1)?).ok()
}

impl SheetLayout {
    /// Set an inclusive row band such as `1:3` or `$1:$3`.
    pub fn repeat_rows(&mut self, text: &str) -> bool {
        let Some((a, b)) = text.split_once(':') else {
            return false;
        };
        let (Some(first), Some(last)) = (row(a), row(b)) else {
            return false;
        };
        if first > last {
            return false;
        }
        self.title_rows = Some((first, last));
        true
    }

    /// Set an inclusive column band such as `A:B` or `$A:$B`.
    pub fn repeat_columns(&mut self, text: &str) -> bool {
        let Some((a, b)) = text.split_once(':') else {
            return false;
        };
        let (Ok(first), Ok(last)) = (Column::from_a1(a), Column::from_a1(b)) else {
            return false;
        };
        if first > last {
            return false;
        }
        self.title_columns = Some((first, last));
        true
    }
}

// Consume the qualifier before finding a comma. A quoted sheet name may
// itself contain commas, apostrophes, ampersands or exclamation marks.
pub(super) fn parse(mut formula: &str, sheet: &str) -> Result<SheetLayout> {
    let mut result = SheetLayout::default();
    let quoted = format!("'{}'!", sheet.replace('\'', "''"));
    let bare = format!("{sheet}!");
    loop {
        let rest = formula
            .strip_prefix(&quoted)
            .or_else(|| formula.strip_prefix(&bare))
            .ok_or_else(ambiguous)?;
        let (band, tail) = rest
            .split_once(',')
            .map_or((rest, None), |(a, b)| (a, Some(b)));
        if !band.starts_with('$')
            || !band.contains(":$")
            || !(result.title_rows.is_none() && result.repeat_rows(band)
                || result.title_columns.is_none() && result.repeat_columns(band))
        {
            return Err(ambiguous());
        }
        let Some(next) = tail else { return Ok(result) };
        formula = next;
    }
}

fn formula(sheet: &str, old: SheetLayout, update: SheetLayout) -> Result<String> {
    // SpreadsheetML escapes in the sheet identity can be interpreted
    // differently by the formula parser and the catalog.
    if sheet.as_bytes().windows(7).any(|s| {
        s[0] == b'_'
            && matches!(s[1], b'x' | b'X')
            && s[2..6].iter().all(u8::is_ascii_hexdigit)
            && s[6] == b'_'
    }) {
        return Err(ambiguous());
    }
    let sheet = sheet.replace('\'', "''");
    let mut parts = Vec::new();
    if let Some((a, b)) = update.title_columns.or(old.title_columns) {
        parts.push(format!("'{sheet}'!${}:${}", a.a1(), b.a1()));
    }
    if let Some((a, b)) = update.title_rows.or(old.title_rows) {
        parts.push(format!("'{sheet}'!${}:${}", a.get() + 1, b.get() + 1));
    }
    Ok(escape_xml(&parts.join(",")))
}

pub(super) fn edited(
    xml: &[u8],
    layout: &guard::Layout,
    catalog: &Catalog,
    selected: &BTreeSet<usize>,
    update: SheetLayout,
) -> Result<Vec<u8>> {
    let mut remaining = selected.clone();
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut depth = 0usize;
    let mut namespace = SPREADSHEETML_NAMESPACE;
    let mut edits = Edits::new();
    let mut index = 0;
    let mut container = None;
    let mut current = None;
    let mut insertion = None;
    let mut prefix = layout.prefix.clone();
    loop {
        let at = origin
            .offset(reader.buffer_position())
            .ok_or_else(ambiguous)?;
        let (ns, event) = reader.read_resolved_event().map_err(|_| ambiguous())?;
        let start = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                if current.is_some() {
                    return Err(ambiguous());
                }
                let local = tag.local_name();
                // The catalog recognises both OOXML dialects. Require the
                // workbook's own dialect for its name table and entries.
                if depth == 0
                    && matches!(
                        ns,
                        ResolveResult::Bound(Namespace(STRICT_SPREADSHEETML_NAMESPACE))
                    )
                {
                    namespace = STRICT_SPREADSHEETML_NAMESPACE;
                }
                let direct =
                    matches!(ns, ResolveResult::Bound(Namespace(value)) if value == namespace);
                if local.as_ref() == b"definedNames" {
                    if depth != 1 || !direct {
                        return Err(ambiguous());
                    }
                    let qname = std::str::from_utf8(tag.name().as_ref())
                        .map_err(|_| ambiguous())?
                        .to_owned();
                    prefix = qname.trim_end_matches("definedNames").to_owned();
                    if start {
                        container = Some(qname);
                    } else {
                        let end = origin
                            .offset(reader.buffer_position())
                            .ok_or_else(ambiguous)?;
                        insertion = Some((end - 2..end, format!("</{qname}>")));
                    }
                } else if local.as_ref() == b"definedName" || container.is_some() {
                    if depth != 2
                        || container.is_none()
                        || local.as_ref() != b"definedName"
                        || !direct
                    {
                        return Err(ambiguous());
                    }
                    guard::attribute(xml, at, &tag, b"name")?;
                    guard::attribute(xml, at, &tag, b"localSheetId")?;
                    let item = catalog.defined_names.get(index).ok_or_else(ambiguous)?;
                    index += 1;
                    if item.name.eq_ignore_ascii_case(NAME) {
                        let sheet = item.local_sheet_id.ok_or_else(ambiguous)? as usize;
                        if selected.contains(&sheet) {
                            if !start
                                || !remaining.remove(&sheet)
                                || item.function
                                || item.xlm
                                || item.vb_procedure
                            {
                                return Err(ambiguous());
                            }
                            let begin = origin
                                .offset(reader.buffer_position())
                                .ok_or_else(ambiguous)?;
                            current = Some((sheet, begin, item));
                        }
                    }
                }
                depth += usize::from(start);
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(ambiguous)?;
                if let Some((sheet, begin, item)) = current.take() {
                    let name = &catalog.sheets[sheet].name;
                    let old = parse(&item.reference, name)?;
                    if update.title_rows.is_some() && update.title_rows != old.title_rows
                        || update.title_columns.is_some()
                            && update.title_columns != old.title_columns
                    {
                        edits.push((begin..at, formula(name, old, update)?));
                    }
                }
                if depth == 1 && container.take().is_some() {
                    insertion = Some((at..at, String::new()));
                }
            },
            Event::Text(_) | Event::GeneralRef(_) => {},
            Event::Eof => break,
            _ if current.is_some() => return Err(ambiguous()),
            _ => {},
        }
    }
    if index != catalog.defined_names.len() {
        return Err(ambiguous());
    }
    if !remaining.is_empty() {
        let mut body = String::new();
        for i in remaining {
            let value = formula(&catalog.sheets[i].name, SheetLayout::default(), update)?;
            body.push_str(&format!("<{prefix}definedName name=\"{NAME}\" localSheetId=\"{i}\">{value}</{prefix}definedName>"));
        }
        if let Some((span, end)) = insertion {
            if !span.is_empty() {
                body = format!(">{body}{end}");
            }
            edits.push((span, body));
        } else {
            let at = layout.insert_at(b"definedNames")?;
            edits.push((
                at..at,
                format!("<{prefix}definedNames>{body}</{prefix}definedNames>"),
            ));
        }
    }
    splice(xml, edits)
}
