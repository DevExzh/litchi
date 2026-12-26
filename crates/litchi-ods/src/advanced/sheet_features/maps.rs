//! Excel imports the ordered style maps on a cell. Calc owns the rules
//! at sheet level. Import standalone maps before editing their ranges and
//! project the final rules over the underlying cell formatting at publication.

mod grid;
mod styles;

use super::{
    Archive, CALCEXT, Format, OFFICE, Rect, Result, STYLE, Span, Splice, TABLE, address,
    after_rows, attribute, cell_runs, cf, children, escape_xml, format_spans, is_element,
    parse_address, parse_format, row_runs, scan, splice_sheet, spreadsheet,
};
use std::borrow::Cow;
use std::collections::BTreeMap;

pub(in crate::advanced) fn condition(value: &str) -> Option<String> {
    let value = value.trim();
    let value = value.strip_prefix("of:").unwrap_or(value);
    if let Some(test) = value.strip_prefix("cell-content()") {
        return Some(test.trim().to_owned());
    }
    if let Some(test) = value.strip_prefix("cell-content-is-")
        && (test.starts_with("between(") || test.starts_with("not-between("))
    {
        return Some(test.to_owned());
    }
    value
        .strip_prefix("is-true-formula(")
        .map(|s| format!("formula-is({s}"))
}

fn expression(test: &str) -> Option<String> {
    let test = test.trim();
    if test.starts_with(['<', '>', '=']) || test.starts_with("!=") {
        return Some(format!("cell-content(){test}"));
    }
    if test.starts_with("between(") || test.starts_with("not-between(") {
        return Some(format!("cell-content-is-{test}"));
    }
    test.strip_prefix("formula-is(")
        .map(|s| format!("is-true-formula({s}"))
}

#[inline(never)]
fn rule(xml: &str, span: &Span) -> Result<Option<cf::Condition>> {
    let Some(condition) = attribute(xml, span, b"style:condition")?.and_then(|s| condition(&s))
    else {
        return Ok(None);
    };
    let Some(apply_style_name) = attribute(xml, span, b"style:apply-style-name")? else {
        return Ok(None);
    };
    Ok(Some(cf::Condition {
        condition,
        apply_style_name,
        base_cell_address: attribute(xml, span, b"style:base-cell-address")?,
    }))
}

fn merge_rect(rects: &mut Vec<Rect>, r: Rect) {
    if let Some(last) = rects.last_mut() {
        if last.0 == r.0 && last.2 == r.2 && last.3 + 1 == r.1 {
            last.3 = r.3;
            return;
        }
        if last.1 == r.1 && last.3 == r.3 && last.2 + 1 == r.0 {
            last.2 = r.2;
            return;
        }
    }
    rects.push(r);
}

/// A map on an unreferenced style is not a worksheet rule. A single rule
/// may be shared by several styles with different ordinary cell properties.
#[cold]
pub(super) fn imported(
    xml: &str,
    spans: &[Span],
    table: usize,
    sheet: &str,
) -> Result<Vec<Format>> {
    let mut by_name = BTreeMap::new();
    let mut assignments = Vec::new();
    let mut keys = BTreeMap::new();
    let mut rules = Vec::new();
    for (i, s) in spans.iter().enumerate().take(table) {
        if !is_element(s, STYLE, "style")
            || attribute(xml, s, b"style:family")?.as_deref() != Some("table-cell")
        {
            continue;
        }
        let Some(name) = attribute(xml, s, b"style:name")? else {
            continue;
        };
        let mut list = Vec::new();
        for child in super::drawing::direct(spans, i, STYLE, "map") {
            let Some(mut rule) = rule(xml, &spans[child])? else {
                continue;
            };
            if let Some((owner, rect)) = rule.base_cell_address.as_deref().and_then(parse_address) {
                rule.base_cell_address = Some(address(owner.as_deref().unwrap_or(sheet), rect));
            }
            // The same rule may be first in one style and second in
            // another. Only identical occurrences in one list need a tie-break.
            let mut key = format!(
                "{}\0{}\0{}",
                rule.condition,
                rule.apply_style_name,
                rule.base_cell_address.as_deref().unwrap_or("")
            );
            while keys.get(&key).is_some_and(|i| list.contains(i)) {
                key.push('\0');
            }
            let index = if let Some(&index) = keys.get(&key) {
                index
            } else {
                let index = rules.len();
                rules.push(rule);
                keys.insert(key, index);
                index
            };
            list.push(index);
        }
        if !list.is_empty() {
            by_name.insert(name, assignments.len());
            assignments.push((list, Vec::new()));
        }
    }
    let mut out = Vec::new();
    if by_name.is_empty() {
        return Ok(out);
    }
    let mut columns = Vec::new();
    for c in super::column_runs(xml, spans, table)? {
        if let Some(name) = attribute(xml, &spans[c.span], b"table:default-cell-style-name")?
            && by_name.contains_key(&name)
        {
            columns.push((c.first, c.first.saturating_add(c.repeat), name));
        }
    }
    let mut order = Vec::new();
    for row in row_runs(xml, spans, table)? {
        let default = attribute(xml, &spans[row.span], b"table:default-cell-style-name")?;
        let mut record = |name: &str, first: u32, end: u32| {
            let Some(&slot) = by_name.get(name) else {
                return;
            };
            let rects = &mut assignments[slot].1;
            if rects.is_empty() {
                order.push(slot);
            }
            merge_rect(
                rects,
                (
                    row.first,
                    first,
                    row.first.saturating_add(row.repeat) - 1,
                    end - 1,
                ),
            );
        };
        for cell in cell_runs(xml, spans, row.span)? {
            let end = cell.first.saturating_add(cell.repeat);
            if let Some(name) = attribute(xml, &spans[cell.span], b"table:style-name")?
                .as_ref()
                .or(default.as_ref())
            {
                record(name, cell.first, end);
            } else {
                let start = columns.partition_point(|c| c.1 <= cell.first);
                for (lo, hi, name) in &columns[start..] {
                    if *lo >= end {
                        break;
                    }
                    record(name, cell.first.max(*lo), end.min(*hi));
                }
            }
        }
    }
    // Each used list contributes precedence edges, even when its members
    // were already seen separately. Only combine ranges after ordering.
    let mut edges = vec![Vec::new(); rules.len()];
    let mut incoming = vec![0usize; rules.len()];
    for &slot in &order {
        for pair in assignments[slot].0.windows(2) {
            edges[pair[0]].push(pair[1]);
            incoming[pair[1]] += 1;
        }
    }
    let mut sorted = Vec::new();
    let mut ranges = vec![Vec::new(); rules.len()];
    for &slot in &order {
        let (list, areas) = &assignments[slot];
        for &i in list {
            if ranges[i].is_empty() && incoming[i] == 0 {
                sorted.push(i);
            }
            ranges[i].extend_from_slice(areas);
        }
    }
    let mut pos = 0;
    while pos < sorted.len() {
        for &next in &edges[sorted[pos]] {
            incoming[next] -= 1;
            if incoming[next] == 0 {
                sorted.push(next);
            }
        }
        pos += 1;
    }
    let mut emit = |i: usize, rects: &mut Vec<Rect>| {
        let condition = &rules[i];
        // Sort in column order to join a disjoint rule's vertical strips.
        for r in rects.iter_mut() {
            *r = (r.1, r.3, r.0, r.2);
        }
        rects.sort_unstable();
        let mut areas = Vec::new();
        for (left, right, top, bottom) in rects.drain(..) {
            merge_rect(&mut areas, (top, left, bottom, right));
        }
        areas.sort_unstable();
        out.push(Format {
            target_range_addresses: areas.into_iter().map(|r| address(sheet, r)).collect(),
            rules: vec![cf::Rule::Condition(condition.clone())],
        });
    };
    for i in sorted {
        emit(i, &mut ranges[i]);
    }
    // Cyclic priorities have no single sheet order. Preserve their
    // suffixes separately on the disjoint ranges of each style.
    for slot in order {
        let (list, areas) = &assignments[slot];
        for &i in list {
            if incoming[i] != 0 {
                emit(i, &mut areas.clone());
            }
        }
    }
    Ok(out)
}

fn promote(
    xml: &str,
    spans: &[Span],
    table: usize,
    container: Option<usize>,
    formats: &[Format],
    max: usize,
) -> Result<Splice> {
    let mut markup = String::new();
    cf::validate_conditional_formats(formats)?;
    for format in formats {
        cf::write_format(&mut markup, format, None);
    }
    super::insert_formats(xml, spans, table, container, markup, max)
}

#[cold]
pub(crate) fn source<'a>(
    package: &Archive,
    bytes: &'a [u8],
    sheet: &str,
    max: usize,
    insertions: usize,
) -> Result<Cow<'a, [u8]>> {
    let xml = package.content_xml();
    if xml.contains(":map") {
        let spans = scan(xml)?;
        let (table, container, catalog) = format_spans(xml, &spans, sheet)?;
        // Make space for an insertion by shortening only the repeated
        // blank tail added for a map that reaches the last row.
        if insertions > 0
            && container.is_some()
            && let Some(row) = row_runs(xml, &spans, table)?.last()
            && row.first.saturating_add(row.repeat) == super::MAX_ROWS
            && let Ok(count) = u32::try_from(insertions)
            && row.repeat > count
        {
            let s = &spans[row.span];
            let tag = &xml[s.start..s.tag_end];
            if s.parent == Some(table)
                && grid::padding_row(tag)?
                && xml[s.tag_end..s.end].split_inclusive('>').all(|part| {
                    part == "</table:table-row>"
                        || part.starts_with("<table:table-cell")
                            && part.ends_with("/>")
                            && !part.contains("office:")
                            && !part.contains("formula")
                })
            {
                let tag = super::set_attr(
                    tag,
                    "table:number-rows-repeated",
                    Some(&(row.repeat - count).to_string()),
                )?;
                let text = tag + &xml[s.tag_end..s.end];
                return Ok(Cow::Owned(splice_sheet(
                    bytes,
                    vec![(s.start..s.end, text.into_bytes())],
                    max,
                )?));
            }
        }
        if catalog.is_empty() {
            let formats = imported(xml, &spans, table, sheet)?;
            if !formats.is_empty() {
                let edit = promote(xml, &spans, table, container, &formats, max)?;
                return Ok(Cow::Owned(splice_sheet(bytes, vec![edit], max)?));
            }
        }
    }
    Ok(Cow::Borrowed(bytes))
}

#[derive(Default)]
struct Rules {
    ranges: Vec<(Rect, usize)>,
    maps: Vec<String>,
}

// Normalize Calc's display names, optional formula prefix and absolute
// address spelling before comparing a map to the desired rule.
#[cold]
fn render(rule: &cf::Condition, names: &BTreeMap<String, String>) -> Option<String> {
    let test = expression(&rule.condition)?;
    let name = names
        .get(&rule.apply_style_name)
        .unwrap_or(&rule.apply_style_name);
    let mut map = format!(
        r#"<style:map style:condition="of:{}" style:apply-style-name="{}""#,
        escape_xml(&test),
        escape_xml(name)
    );
    if let Some(base) = &rule.base_cell_address {
        let normalized = parse_address(base).and_then(|(sheet, rect)| Some(address(&sheet?, rect)));
        map.push_str(&format!(
            r#" style:base-cell-address="{}""#,
            escape_xml(normalized.as_deref().unwrap_or(base))
        ));
    }
    map.push_str("/>");
    Some(map)
}

/// Whether a rule has a standard cell-map representation within the
/// worksheet's logical cell budget. Oversized ranges stay in Calc's catalog.
#[must_use]
#[cold]
pub fn supports_maps(format: &Format) -> bool {
    let mut cells = 0u64;
    for target in &format.target_range_addresses {
        if let Some((_, (a, b, c, d))) = parse_address(target) {
            cells += u64::from(c - a + 1) * u64::from(d - b + 1);
            if cells >= crate::worksheet::validation::MAX_LOGICAL_CELLS as u64 {
                return false;
            }
        }
    }
    format
        .conditions()
        .any(|r| expression(&r.condition).is_some())
}

impl Rules {
    fn push(&mut self, format: &Format, names: &BTreeMap<String, String>) {
        if !supports_maps(format) {
            return;
        }
        for rule in &format.rules {
            let cf::Rule::Condition(rule) = rule else {
                continue;
            };
            if !names.contains_key(&rule.apply_style_name) {
                continue;
            }
            let Some(map) = render(rule, names) else {
                continue;
            };
            for target in &format.target_range_addresses {
                if let Some((_, rect)) = parse_address(target) {
                    self.ranges.push((rect, self.maps.len()));
                }
            }
            self.maps.push(map);
        }
    }
}

// Clear the map before checking whether its named style can go. This also
// makes deleting the last map-only rule observable, even though promoting
// it and dropping its extension leave identical sheet markup.
pub(super) fn edited(bytes: Vec<u8>, sheet: &str, max: usize) -> Result<Vec<u8>> {
    let package = Archive::from_bytes(bytes)?;
    Ok(refresh(&package, &package, max, Update::Sheet(sheet))?
        .unwrap_or_else(|| package.into_bytes()))
}

#[derive(Clone, Copy)]
pub(crate) enum Update<'a> {
    Changed(&'a dyn Fn(&str) -> bool),
    Sheet(&'a str),
    Reconcile(&'a str),
}

#[cold]
pub(crate) fn refresh(
    package: &Archive,
    before: &Archive,
    max: usize,
    update: Update<'_>,
) -> Result<Option<Vec<u8>>> {
    let xml = package.content_xml();
    let old = before.content_xml();
    if !xml.contains(":conditional-format")
        && !old.contains(":conditional-format")
        && !old.contains(":map")
    {
        return Ok(None);
    }
    let spans = scan(xml)?;
    let mut names = BTreeMap::new();
    if let Some(styles) = package.styles_xml() {
        for s in scan(styles)?
            .iter()
            .filter(|s| is_element(s, STYLE, "style"))
        {
            if attribute(styles, s, b"style:family")?.as_deref() == Some("table-cell")
                && let Some(name) = attribute(styles, s, b"style:name")?
            {
                if let Some(display) = attribute(styles, s, b"style:display-name")? {
                    names.insert(display, name.clone());
                }
                names.insert(name.clone(), name);
            }
        }
    }
    let mut styles = styles::Styles::read(xml, &spans, &names)?;
    let mut edits = Vec::new();
    let tables = children(&spans, spreadsheet(&spans)?, TABLE, "table");
    let mut originals = BTreeMap::new();
    let previous = if matches!(update, Update::Changed(_))
        && (tables.len() > 1 || old.contains(":map") && !old.contains(":conditional-format "))
    {
        let prev = scan(old)?;
        for i in children(&prev, spreadsheet(&prev)?, TABLE, "table") {
            if let Some(name) = attribute(old, &prev[i], b"table:name")? {
                originals.insert(name, i);
            }
        }
        Some(prev)
    } else {
        None
    };
    for table in tables {
        let Some(sheet) = attribute(xml, &spans[table], b"table:name")? else {
            continue;
        };
        let existing = previous.as_deref().and_then(|prev| {
            let index = *originals.get(&sheet)?;
            Some((prev, index))
        });
        let ignore = match update {
            Update::Sheet(name) | Update::Reconcile(name) => name != sheet,
            Update::Changed(_) => existing.is_some_and(|(prev, i)| {
                old[prev[i].start..prev[i].end] == xml[spans[table].start..spans[table].end]
            }),
        };
        if ignore {
            styles.retain(xml, &spans, table)?;
            continue;
        }
        let mut rules = Rules::default();
        let containers = super::drawing::direct(&spans, table, CALCEXT, "conditional-formats");
        let mut declared = false;
        for &container in &containers {
            for i in super::drawing::direct(&spans, container, CALCEXT, "conditional-format") {
                declared = true;
                rules.push(&parse_format(xml, &spans, i)?, &names);
            }
        }
        if !declared
            && !matches!(update, Update::Sheet(_))
            && !matches!(update, Update::Changed(explicit) if explicit(&sheet))
        {
            let Some((prev, index)) = existing else {
                styles.retain(xml, &spans, table)?;
                continue;
            };
            if super::drawing::direct(prev, index, CALCEXT, "conditional-formats")
                .iter()
                .all(|&c| super::drawing::direct(prev, c, CALCEXT, "conditional-format").is_empty())
            {
                let formats = imported(old, prev, index, &sheet)?;
                if formats.is_empty() {
                    styles.retain(xml, &spans, table)?;
                    continue;
                }
                edits.push(promote(
                    xml,
                    &spans,
                    table,
                    containers.first().copied(),
                    &formats,
                    max,
                )?);
                for format in &formats {
                    rules.push(format, &names);
                }
            }
        }
        let grid = super::layout::shift::Grid {
            package,
            xml,
            spans: &spans,
            table,
            sheet: &sheet,
        };
        grid::project(&grid, &rules, &mut styles, &mut edits)?;
    }
    if matches!(update, Update::Reconcile(_)) && !styles.inconsistent {
        return Ok(None);
    }
    styles.finish(xml, old, &spans, &mut edits)?;
    if edits.is_empty() {
        return Ok(None);
    }
    splice_sheet(&package.shared_bytes_owner(), edits, max).map(Some)
}
