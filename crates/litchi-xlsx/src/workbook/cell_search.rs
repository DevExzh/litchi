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
    mut matches: impl FnMut(Cell, &str) -> bool,
) -> Result<Option<Cell>> {
    find(xml, Search::Formula(&mut matches))
}

pub(crate) fn occupied(xml: &[u8], area: Rect) -> Result<bool> {
    Ok(find(xml, Search::Occupied(area))?.is_some())
}

/// Whether the area meets merged cells, a spilled array formula or a data
/// table that the area before the change did not already meet.
pub(crate) fn new_overlap(xml: &[u8], area: Rect, before: Option<Rect>) -> Result<bool> {
    let has = |text: &[u8]| memchr::memmem::find(xml, text).is_some();
    let spills = has(b"dataTable") || has(b"\"array\"") || has(b"'array'");
    if !spills && !has(b"mergeCell") {
        return Ok(false);
    }
    Ok(find(xml, Search::Overlap(area, before, spills))?.is_some())
}

#[derive(Default)]
pub(super) struct FormulaAttrs {
    pub kind: Option<String>,
    pub range: Option<String>,
    pub group: Option<String>,
    pub two_inputs: bool,
}

pub(super) fn inputs(
    xml: &[u8],
    visit: &mut dyn FnMut(Cell, &str, FormulaAttrs) -> bool,
) -> Result<bool> {
    Ok(find(xml, Search::Inputs(visit))?.is_none())
}

enum Search<'a> {
    Formula(&'a mut dyn FnMut(Cell, &str) -> bool),
    Inputs(&'a mut dyn FnMut(Cell, &str, FormulaAttrs) -> bool),
    Occupied(Rect),
    Overlap(Rect, Option<Rect>, bool),
}

fn find(xml: &[u8], mut search: Search<'_>) -> Result<Option<Cell>> {
    let area = match &search {
        Search::Occupied(area) | Search::Overlap(area, ..) => Some(*area),
        Search::Formula(_) | Search::Inputs(_) => None,
    };
    let overlap = matches!(search, Search::Overlap(..));
    let mut reader = NsReader::from_reader(xml);
    let decoder = reader.decoder();
    let mut next_row = 0;
    let mut row = 0;
    let mut col = 0;
    let mut cell = None;
    let mut formula = None;
    let mut attrs = FormulaAttrs::default();
    let mut value = false;
    let mut data = false;
    let mut merges = false;
    let mut in_row = false;
    let mut plain_row = false;
    let mut depth = 0usize;
    let mut raw_depth = 0usize;
    let mut root_seen = false;
    loop {
        if plain_row && depth == 3 && raw_depth == 3 {
            skip_values(reader.get_mut(), &mut col);
        }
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
                    data = !empty
                        && !matches!(search, Search::Overlap(_, _, false))
                        && is(b"sheetData");
                    merges = !empty && area.is_some() && is(b"mergeCells");
                } else if merges && depth == 2 && is(b"mergeCell") {
                    let reference = unqualified_attribute_value(&e, b"ref", decoder)?
                        .ok_or_else(|| invalid("missing merged-cell reference"))?;
                    let merged = Rect::from_a1(&reference)?;
                    if let Some(area) = area
                        && crate::merge::overlaps(area, merged)
                        && !matches!(search, Search::Overlap(_, Some(old), _) if crate::merge::overlaps(old, merged))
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
                    plain_row = !empty
                        && matches!(search, Search::Inputs(_))
                        && e.name().as_ref() == b"row";
                    in_row = !empty
                        && (overlap
                            || area
                                .is_none_or(|a| (a.start().row().get()..a.end().0).contains(&row)));
                } else if in_row && depth == 3 && is(b"c") {
                    let at = match unqualified_attribute_value(&e, b"r", decoder)? {
                        Some(r) => Cell::from_a1(&r)?,
                        None => Cell::at(row, col)?,
                    };
                    col = at.column().get() + 1;
                    let selected = overlap || area.is_none_or(|a| a.contains(at));
                    if area.is_some()
                        && !overlap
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
                    if let Search::Overlap(area, before, _) = search {
                        if is(b"f")
                            && let Some(kind) = unqualified_attribute_value(&e, b"t", decoder)?
                            && matches!(kind.as_str(), "array" | "dataTable")
                            && let Some(result) = unqualified_attribute_value(&e, b"ref", decoder)?
                            && let Ok(result) = Rect::from_a1(&result)
                            // Excel allows an array formula of one cell in a table.
                            && (kind == "dataTable" || result.rows() > 1 || result.columns() > 1)
                            && crate::merge::overlaps(area, result)
                            && before.is_none_or(|old| !crate::merge::overlaps(old, result))
                        {
                            return Ok(cell);
                        }
                    } else if area.is_some() {
                        if is(b"is") || is(b"f") {
                            return Ok(cell);
                        }
                        value = !empty && is(b"v");
                    } else if is(b"f") {
                        if let Search::Inputs(visit) = &mut search
                            && let Some(at) = cell
                        {
                            attrs.kind = unqualified_attribute_value(&e, b"t", decoder)?;
                            if attrs.kind.is_some() {
                                attrs.range = unqualified_attribute_value(&e, b"ref", decoder)?;
                                attrs.group = unqualified_attribute_value(&e, b"si", decoder)?;
                                if attrs.kind.as_deref() == Some("dataTable") {
                                    attrs.two_inputs = matches!(
                                        unqualified_attribute_value(&e, b"dt2D", decoder)?
                                            .as_deref(),
                                        Some("1" | "true")
                                    );
                                }
                            }
                            if empty && visit(at, "", std::mem::take(&mut attrs)) {
                                return Ok(cell);
                            }
                        }
                        if !empty {
                            formula = Some(String::new());
                        }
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
                        if let (Some(at), Some(text)) = (cell, formula.take())
                            && match &mut search {
                                Search::Inputs(visit) => {
                                    visit(at, &text, std::mem::take(&mut attrs))
                                },
                                Search::Formula(matches) => matches(at, &text),
                                _ => false,
                            }
                        {
                            return Ok(cell);
                        }
                    },
                    3 => cell = None,
                    2 => {
                        in_row = false;
                        plain_row = false;
                    },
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

// In an unprefixed SpreadsheetML row, consume only complete scalar cells.
// These records cannot change namespace scope or nesting. The input scan
// needs no byte offsets, but the next cell can have an implicit address.
fn skip_values(input: &mut &[u8], col: &mut u32) {
    while let Some(cell) = input.strip_prefix(br#"<c r=""#) {
        let Some(end) = memchr::memchr(b'"', cell) else {
            break;
        };
        let rest = &cell[end + 1..];
        let Some(value) = rest
            .strip_prefix(b"><v>")
            .or_else(|| rest.strip_prefix(br#" t="s"><v>"#))
        else {
            break;
        };
        let Some(close) = memchr::memchr2(b'<', b'&', value) else {
            break;
        };
        let Some(tail) = value[close..].strip_prefix(b"</v></c>") else {
            break;
        };
        let Some(at) = std::str::from_utf8(&cell[..end])
            .ok()
            .and_then(|s| Cell::from_a1(s).ok())
        else {
            break;
        };
        *col = at.column().get() + 1;
        *input = tail;
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn input_scan_keeps_implicit_columns_and_prefixed_formulas() {
        let xml = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
            xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
            <row r="3"><c r="B3" t="s"><v>1</v></c><c><f>A3</f></c><c r="D3"><v>4</v></c><c r="E3"><v>1</v><f>F3</f></c><c><x:f>Q3</x:f></c></row>
            <row r="4"><c r="G4"><v>2</v></c><c r="B4"><v>2</v></c><c r="K4" xmlns=""><v>4</v></c><c><f>1</f></c></row>
            <x:row r="5" xmlns="urn:foreign"><c r="G5"><v>4</v></c><x:c><x:f>2</x:f></x:c></x:row>
            </sheetData></worksheet>"#;
        let mut found = Vec::new();
        assert!(
            super::inputs(xml, &mut |at, _, _| {
                found.push(at.a1());
                false
            })
            .unwrap()
        );
        assert_eq!(found, ["C3", "E3", "F3", "C4", "A5"]);
    }
}
