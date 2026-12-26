//! Excel reads standard cell style maps. Calc prefers the matching
//! calcext rules when the document carries both.

use super::{
    Archive, Format, OFFICE, Rect, Result, STYLE, Span, Splice, TABLE, append_automatic_styles,
    attribute, automatic_styles, cell_runs, cf, children, column_runs, escape_xml, is_element,
    parse_address, parse_format, row_runs,
};

const PREFIX: &str = "Litchi_Map_";

/// A newly authored workbook can have content.xml alone.
pub(super) fn styles(source: &[u8], markup: &str) -> Result<Vec<u8>> {
    let xml = format!(
        r#"<office:document-styles xmlns:office="{OFFICE}" office:version="1.3"><office:styles>{markup}</office:styles></office:document-styles>"#
    );
    Ok(Archive::from_bytes(source.to_vec())?
        .replace_styles_xml(Some(&xml))?
        .into_bytes())
}

/// A comparison or formula with a single base cell. The style to apply
/// is the same named style that Calc uses.
fn map(format: &Format) -> Option<(Rect, String)> {
    let [cf::Rule::Condition(rule)] = format.rules.as_slice() else {
        return None;
    };
    let [address] = format.target_range_addresses.as_slice() else {
        return None;
    };
    let (_, rect) = parse_address(address)?;
    let base = rule.base_cell_address.as_deref()?;
    if rule.apply_style_name == "Default" {
        return None;
    }
    let text = &rule.condition;
    let condition = if let Some(formula) = text.strip_prefix("formula-is(") {
        format!("is-true-formula({formula}")
    } else if text.starts_with("between(") || text.starts_with("not-between(") {
        format!("cell-content-is-{text}")
    } else if text.starts_with(['<', '>', '=']) || text.starts_with("!=") {
        format!("cell-content(){text}")
    } else {
        return None;
    };
    let style = escape_xml(&rule.apply_style_name);
    let base = escape_xml(base);
    let condition = escape_xml(&condition);
    Some((
        rect,
        format!(
            r#"<style:map style:condition="of:{condition}" style:apply-style-name="{style}" style:base-cell-address="{base}"/>"#
        ),
    ))
}

/// A map can be attached directly when all the cells exist, no repeated
/// run straddles the edges, and no explicit or inherited format would be
/// displaced. Never attach a map to only part of the requested range.
fn targets(
    xml: &str,
    spans: &[Span],
    table: usize,
    rect: Rect,
    previous: Option<&str>,
) -> Option<Vec<usize>> {
    let (top, left, bottom, right) = rect;
    let inherited = |index: usize| {
        let span = &spans[index];
        xml[span.start..span.tag_end].contains("default-cell-style-name")
            && super::super::resolved_attribute(xml, spans, index, TABLE, "default-cell-style-name")
                .ok()
                .is_none_or(|name| name.is_some_and(|s| s != "Default"))
    };
    for col in column_runs(xml, spans, table).ok()? {
        if col.first <= right && col.first.saturating_add(col.repeat) > left && inherited(col.span)
        {
            return None;
        }
    }
    let mut cells = Vec::new();
    let mut count = 0u64;
    for row in row_runs(xml, spans, table).ok()? {
        let end = row.first.checked_add(row.repeat - 1)?;
        if row.first > bottom || end < top {
            continue;
        }
        if row.first < top || end > bottom || inherited(row.span) {
            return None;
        }
        for cell in cell_runs(xml, spans, row.span).ok()? {
            let end = cell.first.checked_add(cell.repeat - 1)?;
            if cell.first > right || end < left {
                continue;
            }
            let span = &spans[cell.span];
            if cell.first < left
                || end > right
                || span.local != "table-cell"
                || !xml[span.start..span.tag_end].starts_with("<table:")
                || xml[span.start..span.tag_end].contains(":style-name")
                    && super::super::resolved_attribute(xml, spans, cell.span, TABLE, "style-name")
                        .ok()?
                        .is_some_and(|s| Some(s.as_str()) != previous)
            {
                return None;
            }
            cells.push(cell.span);
            count += u64::from(cell.repeat) * u64::from(row.repeat);
        }
    }
    (count == u64::from(bottom - top + 1) * u64::from(right - left + 1)).then_some(cells)
}

pub(super) fn edits(
    xml: &str,
    spans: &[Span],
    table: usize,
    before: Option<usize>,
    after: Option<&Format>,
) -> Result<Vec<Splice>> {
    let next = after.and_then(map);
    let old = before
        .filter(|_| xml.contains(PREFIX))
        .and_then(|i| map(&parse_format(xml, spans, i).ok()?));
    if next.is_none() && old.is_none() {
        return Ok(Vec::new());
    }
    let (host, names) = automatic_styles(xml, spans);
    let mut previous = None;
    if let (Some(host), Some((_, markup))) = (host, &old) {
        for index in children(spans, host, STYLE, "style") {
            let style = &spans[index];
            if xml.get(style.tag_end..style.close_start) == Some(markup)
                && let Some(name) =
                    attribute(xml, style, b"style:name")?.filter(|n| n.starts_with(PREFIX))
            {
                previous = Some((style, name));
                break;
            }
        }
    }
    let mut edits = Vec::new();
    let previous_name = previous.as_ref().map(|(_, n)| n.as_str());
    let mut assigned = Vec::new();
    let mut name = String::new();
    if let Some((rect, markup)) = next
        && let Some(cells) = targets(xml, spans, table, rect, previous_name)
    {
        assigned = cells;
        let last = names
            .iter()
            .filter_map(|n| n.strip_prefix(PREFIX)?.parse::<u64>().ok())
            .max()
            .unwrap_or_default();
        name = format!("{PREFIX}{}", u128::from(last) + 1);
        let style = format!(
            r#"<style:style xmlns:style="{STYLE}" style:name="{name}" style:family="table-cell">{markup}</style:style>"#
        );
        let style = super::bind(
            style,
            xml,
            "of",
            "urn:oasis:names:tc:opendocument:xmlns:of:1.2",
        );
        edits.push(append_automatic_styles(xml, spans, style)?);
    }
    if let Some((style, _)) = &previous {
        // A move must not delete a working Excel rule just because its new
        // cells have styles or a repeated run which cannot take the map.
        if assigned.is_empty()
            && let (Some(i), Some(new)) = (before, after)
            && parse_format(xml, spans, i)?.target_range_addresses != new.target_range_addresses
        {
            return Err(litchi_core::Error::Refused(
                litchi_core::edit::Refusal::new(
                    litchi_core::edit::RefusalKind::UnsupportedProperty,
                    "ref",
                    "the ODS conditional style needs one range of existing, unstyled cells",
                ),
            ));
        }
        edits.push((style.start..style.end, Vec::new()));
    }
    if assigned.is_empty() && previous.is_none() {
        return Ok(edits);
    }
    let mut assigned = assigned.into_iter().peekable();
    for (index, span) in spans.iter().enumerate().skip(table + 1) {
        if span.start >= spans[table].end {
            break;
        }
        if !is_element(span, TABLE, "table-cell") {
            continue;
        }
        let apply = assigned.next_if_eq(&index).is_some();
        let tag = &xml[span.start..span.tag_end];
        let had = previous_name.is_some()
            && tag.contains(PREFIX)
            && attribute(xml, span, b"table:style-name")?.as_deref() == previous_name;
        if apply || had {
            // Add or remove just our attribute, retaining the spelling of
            // every other attribute on a cell we style.
            let mut tag = tag.to_owned();
            if let Some(old) = previous_name.filter(|_| had) {
                let assignment = format!(r#" table:style-name="{old}""#);
                tag = if tag.contains(&assignment) {
                    tag.replacen(&assignment, "", 1)
                } else {
                    super::set_attr(&tag, "table:style-name", None)?
                };
            }
            if apply {
                let at = tag.len() - if tag.ends_with("/>") { 2 } else { 1 };
                tag.insert_str(at, &format!(r#" table:style-name="{name}""#));
            }
            edits.push((span.start..span.tag_end, tag.into_bytes()));
        }
    }
    Ok(edits)
}
