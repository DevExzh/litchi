//! Read the worksheet records needed to check a table expansion or defined-name edit.

use crate::error::{Result, invalid, malformed};
use crate::raw::{
    namespace::is_spreadsheetml_name,
    worksheet::{MAX_XML_DEPTH, parse_one_based_row},
};
use litchi_ooxml_common::xml::{decode_xml_reference, unqualified_attribute_value};
use litchi_sheet::{Cell, Rect};
use quick_xml::{events::Event, name::ResolveResult, reader::NsReader};

pub(super) fn first_formula(
    xml: &[u8],
    mut matches: impl FnMut(&str) -> bool,
) -> Result<Option<Cell>> {
    find(xml, Search::Formula(&mut matches))
}

pub(crate) fn occupied(xml: &[u8], area: Rect) -> Result<bool> {
    Ok(find(xml, Search::Occupied(area))?.is_some())
}

pub(crate) fn new_merge_overlap(xml: &[u8], area: Rect, before: Option<Rect>) -> Result<bool> {
    Ok(find(xml, Search::Merge(area, before))?.is_some())
}

enum Search<'a> {
    Formula(&'a mut dyn FnMut(&str) -> bool),
    Occupied(Rect),
    Merge(Rect, Option<Rect>),
}

fn find(xml: &[u8], mut search: Search<'_>) -> Result<Option<Cell>> {
    let area = match &search {
        Search::Occupied(area) | Search::Merge(area, _) => Some(*area),
        Search::Formula(_) => None,
    };
    let mut reader = NsReader::from_reader(xml);
    let decoder = reader.decoder();
    let mut next_row = 0;
    let mut row = 0;
    let mut col = 0;
    let mut cell = None;
    let mut formula = None;
    let mut value = false;
    let mut data = false;
    let mut merges = false;
    let mut in_row = false;
    let mut depth = 0usize;
    let mut raw_depth = 0usize;
    let mut root_seen = false;
    loop {
        let (ns, event) = reader.read_resolved_event().map_err(malformed)?;
        match &event {
            Event::Start(_) if raw_depth >= MAX_XML_DEPTH => {
                return Err(invalid(format!(
                    "worksheet XML exceeds {MAX_XML_DEPTH} levels"
                )));
            },
            Event::Start(_) => raw_depth += 1,
            Event::End(_) => {
                raw_depth = raw_depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("unexpected worksheet end tag"))?;
            },
            _ => {},
        }
        // An edit must preserve data that another Excel version reads in a
        // compatibility branch. Inspect both branches without counting the wrappers.
        if matches!(&ns, ResolveResult::Bound(uri)
            if uri.as_ref() == litchi_ooxml_common::mce::NAMESPACE.as_bytes())
        {
            continue;
        }
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                let is = |local: &[u8]| is_spreadsheetml_name(&ns, e.name(), local);
                if depth == 0 {
                    let valid = if area.is_none() {
                        crate::raw::namespace::is_grid_root(&ns, e.name())
                    } else {
                        is(b"worksheet")
                    };
                    if root_seen || !valid {
                        return Err(invalid("expected a single SpreadsheetML worksheet root"));
                    }
                    root_seen = true;
                } else if depth == 1 {
                    data = !empty && !matches!(search, Search::Merge(..)) && is(b"sheetData");
                    merges = !empty && area.is_some() && is(b"mergeCells");
                } else if merges && depth == 2 && is(b"mergeCell") {
                    let reference = unqualified_attribute_value(&e, b"ref", decoder)?
                        .ok_or_else(|| invalid("missing merged-cell reference"))?;
                    let merged = Rect::from_a1(&reference)?;
                    if let Some(area) = area
                        && crate::merge::overlaps(area, merged)
                        && !matches!(search, Search::Merge(_, Some(old)) if crate::merge::overlaps(old, merged))
                    {
                        return Ok(Some(area.start()));
                    }
                } else if data && depth == 2 && is(b"row") {
                    row = match unqualified_attribute_value(&e, b"r", decoder)? {
                        Some(r) => parse_one_based_row(&r)? - 1,
                        None => next_row,
                    };
                    next_row = row
                        .checked_add(1)
                        .ok_or_else(|| invalid("worksheet row overflow"))?;
                    col = 0;
                    in_row = !empty
                        && area.is_none_or(|a| (a.start().row().get()..a.end().0).contains(&row));
                } else if in_row && depth == 3 && is(b"c") {
                    let at = match unqualified_attribute_value(&e, b"r", decoder)? {
                        Some(r) => Cell::from_a1(&r)?,
                        None => Cell::at(row, col)?,
                    };
                    col = at.column().get() + 1;
                    let selected = area.is_none_or(|a| a.contains(at));
                    if area.is_some()
                        && selected
                        && let Some(kind) = unqualified_attribute_value(&e, b"t", decoder)?
                        && !matches!(kind.as_str(), "n" | "s" | "inlineStr" | "b" | "d" | "e")
                    {
                        // A stored empty string and an unfamiliar cell type both
                        // occupy the coordinate, even on a self-closing cell.
                        return Ok(Some(at));
                    }
                    cell = (!empty && selected).then_some(at);
                } else if cell.is_some() && depth == 4 {
                    if area.is_some() {
                        if is(b"is") || is(b"f") {
                            return Ok(cell);
                        }
                        value = !empty && is(b"v");
                    } else if !empty && is(b"f") {
                        formula = Some(String::new());
                    }
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::Text(e) => {
                if value && !e.is_empty() {
                    return Ok(cell);
                }
                if let Some(text) = &mut formula {
                    text.push_str(&e.decode().map_err(malformed)?);
                }
            },
            Event::CData(e) => {
                if value && !e.is_empty() {
                    return Ok(cell);
                }
                if let Some(text) = &mut formula {
                    text.push_str(&e.decode().map_err(malformed)?);
                }
            },
            Event::GeneralRef(e) => {
                if value {
                    return Ok(cell);
                }
                if let Some(text) = &mut formula {
                    text.push_str(&decode_xml_reference(&e)?);
                }
            },
            Event::End(_) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("unexpected worksheet end tag"))?;
                match depth {
                    4 => {
                        value = false;
                        if let (Some(text), Search::Formula(matches)) =
                            (formula.take(), &mut search)
                            && matches(&text)
                        {
                            return Ok(cell);
                        }
                    },
                    3 => cell = None,
                    2 => in_row = false,
                    1 => {
                        data = false;
                        merges = false;
                    },
                    _ => {},
                }
            },
            Event::Eof if root_seen && depth == 0 && raw_depth == 0 => return Ok(None),
            Event::Eof => return Err(invalid("incomplete worksheet XML")),
            _ => {},
        }
    }
}
