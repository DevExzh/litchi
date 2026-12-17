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
use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::ops::Range;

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

// A quoted qualifier can contain separators and doubled apostrophes.
// A bare qualifier must be one identifier, never a formula expression.
fn qualifier(input: &str) -> Result<(String, &str)> {
    let (name, rest) = if let Some(mut tail) = input.strip_prefix('\'') {
        let mut name = String::new();
        loop {
            let (part, next) = tail.split_once('\'').ok_or_else(ambiguous)?;
            name.push_str(part);
            if let Some(rest) = next.strip_prefix('!') {
                break (name, rest);
            }
            tail = next.strip_prefix('\'').ok_or_else(ambiguous)?;
            name.push('\'');
        }
    } else {
        let (name, rest) = input.split_once('!').ok_or_else(ambiguous)?;
        let mut chars = name.chars();
        if !chars.next().is_some_and(|c| c.is_alphabetic() || c == '_')
            || !chars.all(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
        {
            return Err(ambiguous());
        }
        (name.to_owned(), rest)
    };
    Ok((name, rest))
}

fn parse(mut formula: &str, sheet: &str) -> Result<SheetLayout> {
    let mut result = SheetLayout::default();
    loop {
        let (name, rest) = qualifier(formula)?;
        // Formula references preserve non-ASCII spelling. Catalog lookup
        // also folds and normalizes Unicode, which can change the target.
        if !name.eq_ignore_ascii_case(sheet) {
            return Err(ambiguous());
        }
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

fn formula(sheet: &str, old: SheetLayout, update: SheetLayout) -> String {
    let sheet = sheet.replace('\'', "''");
    let mut parts = Vec::new();
    if let Some((a, b)) = update.title_columns.or(old.title_columns) {
        parts.push(format!("'{sheet}'!${}:${}", a.a1(), b.a1()));
    }
    if let Some((a, b)) = update.title_rows.or(old.title_rows) {
        parts.push(format!("'{sheet}'!${}:${}", a.get() + 1, b.get() + 1));
    }
    escape_xml(&parts.join(","))
}

// The catalog is a consumer projection. It resolves alternate content and
// coalesces repeated names, so it cannot establish physical ownership.
#[derive(Default)]
pub(super) struct Table {
    spans: BTreeMap<usize, Range<usize>>,
    prefix: String,
    insertion: Option<(Range<usize>, String)>,
}

fn escape_in(value: &str) -> bool {
    value.as_bytes().windows(7).any(|s| {
        s[0] == b'_'
            && matches!(s[1], b'x' | b'X')
            && s[2..6].iter().all(u8::is_ascii_hexdigit)
            && s[6] == b'_'
    })
}

fn check_identity(sheet: &str) -> Result<()> {
    // Literal carriage returns become line feeds in formula text. A
    // SpreadsheetML escape can also change identity across a rename.
    if sheet.contains('\r') || escape_in(sheet) {
        return Err(ambiguous());
    }
    Ok(())
}

/// The general dependency writer matches sheet names using catalog rules.
/// Verify scoped print titles against their actual formula spelling before
/// publishing a rename. A sheet without titles needs no such restriction.
pub(crate) fn check_title_rename(
    names: &[crate::raw::DefinedName],
    index: usize,
    before: &str,
    catalog: &Catalog,
    position: usize,
) -> Result<()> {
    let after = &catalog.sheets.get(position).ok_or_else(ambiguous)?.name;
    for entry in names
        .iter()
        .filter(|n| n.local_sheet_id == Some(index as u32))
    {
        let is_title = entry.name.eq_ignore_ascii_case(NAME)
            || (escape_in(&entry.name)
                && crate::raw::strings::decode_spreadsheet_text(&entry.name)?
                    .eq_ignore_ascii_case(NAME));
        if !is_title {
            continue;
        }
        check_identity(after)?;
        // The title writer emits simple bands. For other expressions,
        // refuse a qualifier matched only by Unicode folding, without
        // changing admission of unrelated formulas.
        let mut rest = entry.reference.as_str();
        while let Ok((spelling, band)) = qualifier(rest) {
            if !spelling.eq_ignore_ascii_case(before) && crate::sheet::equivalent(&spelling, before)
            {
                return Err(ambiguous());
            }
            let Some((_, next)) = band.split_once(',') else {
                break;
            };
            rest = next;
        }
        if let Ok(original) = parse(&entry.reference, before) {
            let changed = catalog
                .defined_names
                .iter()
                .find(|n| {
                    n.local_sheet_id == Some(position as u32)
                        && n.name.eq_ignore_ascii_case(&entry.name)
                })
                .ok_or_else(ambiguous)?;
            if parse(&changed.reference, after)? != original {
                return Err(ambiguous());
            }
        }
    }
    Ok(())
}

impl Table {
    fn existing(&self, xml: &[u8], index: usize, sheet: &str) -> Result<SheetLayout> {
        check_identity(sheet)?;
        let Some(span) = self.spans.get(&index) else {
            return Ok(SheetLayout::default());
        };
        let text = std::str::from_utf8(&xml[span.clone()]).map_err(|_| ambiguous())?;
        parse(
            &quick_xml::escape::unescape(text).map_err(|_| ambiguous())?,
            sheet,
        )
    }
}

impl Table {
    pub(super) fn for_replay(xml: &[u8], count: usize) -> Result<Self> {
        // Every spelling of the built-in starts with _x (in either case)
        // or uses an XML character reference. Unrelated names are common.
        if !xml.contains(&b'&')
            && memchr::memmem::find(xml, b"_x").is_none()
            && memchr::memmem::find(xml, b"_X").is_none()
        {
            return Ok(Self::default());
        }
        guard::workbook(xml, count)?;
        resolve(xml, count)
    }

    pub(super) fn project(&self, xml: &[u8], index: usize, sheet: &str) -> Result<SheetLayout> {
        if !self.spans.contains_key(&index) {
            return Ok(SheetLayout::default());
        }
        self.existing(xml, index, sheet)
    }
}

fn resolve(xml: &[u8], count: usize) -> Result<Table> {
    let mut table = Table::default();
    let mut identities = HashSet::new();
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut depth = 0usize;
    let mut namespace = SPREADSHEETML_NAMESPACE;
    let mut in_names = false;
    let mut current = None;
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
                    table.prefix = qname.trim_end_matches("definedNames").to_owned();
                    if start {
                        in_names = true;
                    } else {
                        let end = origin
                            .offset(reader.buffer_position())
                            .ok_or_else(ambiguous)?;
                        table.insertion = Some((end - 2..end, format!("</{qname}>")));
                    }
                } else if local.as_ref() == b"definedName" || in_names {
                    if depth != 2 || !in_names || local.as_ref() != b"definedName" || !direct {
                        return Err(ambiguous());
                    }
                    let attr = |key: &[u8]| -> Result<Option<String>> {
                        let range = guard::attribute(xml, at, &tag, key)?;
                        if range.is_empty() {
                            return Ok(None);
                        }
                        let raw = std::str::from_utf8(&xml[range]).map_err(|_| ambiguous())?;
                        Ok(Some(
                            quick_xml::escape::unescape(raw)
                                .map_err(|_| ambiguous())?
                                .into_owned(),
                        ))
                    };
                    let name = attr(b"name")?.ok_or_else(ambiguous)?;
                    let index = attr(b"localSheetId")?
                        .map(|n| n.trim().parse::<usize>().map_err(|_| ambiguous()))
                        .transpose()?;
                    let decoded = crate::raw::strings::decode_spreadsheet_text(&name)
                        .map_err(|_| ambiguous())?;
                    if index.is_some_and(|i| i >= count)
                        || !identities.insert((index, decoded.to_ascii_lowercase()))
                    {
                        return Err(ambiguous());
                    }
                    if decoded.eq_ignore_ascii_case(NAME) {
                        let i = index.ok_or_else(ambiguous)?;
                        if !start || name != decoded {
                            return Err(ambiguous());
                        }
                        for key in [b"function".as_slice(), b"vbProcedure", b"xlm"] {
                            if !matches!(attr(key)?.as_deref(), None | Some("false" | "0")) {
                                return Err(ambiguous());
                            }
                        }
                        current = Some((
                            i,
                            origin
                                .offset(reader.buffer_position())
                                .ok_or_else(ambiguous)?,
                        ));
                    }
                }
                depth += usize::from(start);
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(ambiguous)?;
                if let Some((index, start)) = current.take() {
                    table.spans.insert(index, start..at);
                }
                if depth == 1 && in_names {
                    table.insertion = Some((at..at, String::new()));
                    in_names = false;
                }
            },
            Event::Text(_) | Event::GeneralRef(_) => {},
            Event::Eof => return Ok(table),
            _ if current.is_some() => return Err(ambiguous()),
            _ => {},
        }
    }
}

pub(super) fn edited(
    xml: &[u8],
    layout: &guard::Layout,
    catalog: &Catalog,
    selected: &BTreeSet<usize>,
    update: SheetLayout,
) -> Result<Vec<u8>> {
    let table = resolve(xml, catalog.sheets.len())?;
    let prefix = if table.insertion.is_some() {
        &table.prefix
    } else {
        &layout.prefix
    };
    let mut edits = Edits::new();
    let mut body = String::new();
    for &i in selected {
        let name = &catalog.sheets[i].name;
        let old = table.existing(xml, i, name)?;
        if update.title_rows.is_none_or(|v| Some(v) == old.title_rows)
            && update
                .title_columns
                .is_none_or(|v| Some(v) == old.title_columns)
        {
            continue;
        }
        let value = formula(name, old, update);
        if let Some(span) = table.spans.get(&i) {
            edits.push((span.clone(), value));
        } else {
            body.push_str(&format!("<{prefix}definedName name=\"{NAME}\" localSheetId=\"{i}\">{value}</{prefix}definedName>"));
        }
    }
    if !body.is_empty() {
        if let Some((span, end)) = table.insertion {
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
