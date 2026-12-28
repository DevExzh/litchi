//! Excel imports the ordered style maps on a cell. Calc owns the rules
//! at sheet level. Import standalone maps before editing their ranges and
//! project the final rules over the underlying cell formatting at publication.

mod grid;
mod namespaces;
pub(super) mod predicates;
pub use namespaces::map_namespaces;
mod splice;
mod styles;
use splice::{Change, Fragment, Plan};
pub(in crate::advanced) use styles::{meaning, plain};

use super::{
    Archive, CALCEXT, Format, OFFICE, Rect, Result, STYLE, Span, Splice, TABLE, address,
    after_rows, attribute, cell_runs, cf, children, format_spans, is_element, parse_address,
    parse_format, row_runs, scan, splice_sheet, spreadsheet,
};
use std::borrow::Cow;
use std::collections::BTreeMap;
use std::ops::Range;

// The catalog and the grid use the same lookup for producer names,
// aliases, semantic map keys and the ordinary style behind each map.
#[inline(never)]
fn lookup<'a, T>(entries: &'a BTreeMap<String, T>, key: &str) -> Option<&'a T> {
    entries.get(key)
}

#[inline(never)]
pub(super) fn cell_style(xml: &str, spans: &[Span], i: usize) -> Result<Option<String>> {
    if is_element(&spans[i], STYLE, "style")
        && attribute(xml, &spans[i], b"style:family")?.as_deref() == Some("table-cell")
    {
        attribute(xml, &spans[i], b"style:name")
    } else {
        Ok(None)
    }
}

// Explicit removal must ignore scalar values that happen to spell a
// style name. Unknown attributes still protect the style. Automatic
// cleanup calls visit_attributes directly and keeps ambiguous matches.
pub(in crate::advanced) fn references(xml: &str, visit: &mut dyn FnMut(usize, &str)) -> Result<()> {
    visit_attributes(xml, &mut |at, _, key, value| {
        if !matches!(
            key,
            "office:value-type"
                | "office:value"
                | "office:string-value"
                | "office:boolean-value"
                | "office:date-value"
                | "office:time-value"
                | "office:currency"
                | "table:name"
                | "table:formula"
        ) && !key.starts_with("fo:")
            && !key.starts_with("svg:")
        {
            visit(at, value);
        }
    })
}

fn visit_start_tags(
    xml: &str,
    visit: &mut dyn FnMut(usize, &quick_xml::events::BytesStart<'_>) -> Result<()>,
) -> Result<()> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(xml);
    loop {
        let at = usize::try_from(reader.buffer_position())
            .map_err(|_| super::invalid_error("invalid ODS reference offset"))?;
        match reader
            .read_event()
            .map_err(|_| super::invalid_error("invalid ODS style reference"))?
        {
            Event::Start(tag) | Event::Empty(tag) => visit(at, &tag)?,
            Event::Eof => return Ok(()),
            _ => {},
        }
    }
}

fn visit_attributes(xml: &str, visit: &mut dyn FnMut(usize, &[u8], &str, &str)) -> Result<()> {
    visit_start_tags(xml, &mut |at, tag| {
        for attr in tag.attributes().with_checks(false) {
            let attr = attr.map_err(|_| super::invalid_error("invalid ODS style attribute"))?;
            let value = attr
                .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, tag.decoder())
                .map_err(|_| super::invalid_error("invalid ODS style reference"))?;
            let key = std::str::from_utf8(attr.key.as_ref())
                .map_err(|_| super::invalid_error("invalid ODS attribute name"))?;
            visit(at, tag.name().as_ref(), key, &value);
        }
        Ok(())
    })
}

// Only the exact defining attribute is exempt. Aliases, duplicate
// definitions and unfamiliar users in either part keep the style.
pub(super) fn unused(
    owner: &str,
    other: &str,
    spans: &[Span],
    mut candidates: BTreeMap<String, usize>,
) -> Result<Vec<Splice>> {
    for (xml, own) in [(other, false), (owner, true)] {
        if candidates.is_empty() {
            return Ok(Vec::new());
        }
        visit_attributes(xml, &mut |at, _, key, value| {
            if let Some(&i) = candidates.get(value)
                && !(own && key == "style:name" && spans[i].start == at)
            {
                candidates.remove(value);
            }
        })?;
    }
    Ok(candidates
        .into_values()
        .map(|i| (spans[i].start..spans[i].end, Vec::new()))
        .collect())
}

pub(crate) fn condition(value: &str) -> Option<String> {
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
    Ok(decoded_rule(
        &super::tag_parts(&xml[span.start..span.tag_end])?.1,
    ))
}

fn decoded_rule(attrs: &[(String, String)]) -> Option<cf::Condition> {
    let get = |name| attrs.iter().find(|(k, _)| k == name).map(|(_, v)| v);
    Some(cf::Condition {
        condition: condition(get("style:condition")?)?,
        apply_style_name: get("style:apply-style-name")?.clone(),
        base_cell_address: get("style:base-cell-address").cloned(),
    })
}

#[inline(never)]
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
    mut originals: Option<&mut Vec<Option<String>>>,
) -> Result<Vec<Format>> {
    let mut by_name = BTreeMap::new();
    let mut assignments = Vec::new();
    let mut keys = BTreeMap::new();
    let mut rules = Vec::new();
    for i in 0..table {
        let Some(name) = cell_style(xml, spans, i)? else {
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
            while lookup(&keys, &key).is_some_and(|i| list.contains(i)) {
                key.push('\0');
            }
            let index = if let Some(&index) = lookup(&keys, &key) {
                index
            } else {
                let index = rules.len();
                let spelling = if originals.is_some() {
                    predicates::promoted(xml, &spans[child], &rule.condition)?
                } else {
                    None
                };
                rules.push((rule, spelling));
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
            && lookup(&by_name, &name).is_some()
        {
            columns.push((c.first, c.first.saturating_add(c.repeat), name));
        }
    }
    let mut order = Vec::new();
    for row in row_runs(xml, spans, table)? {
        let default = attribute(xml, &spans[row.span], b"table:default-cell-style-name")?;
        let mut record = |name: &str, first: u32, end: u32| {
            let Some(&slot) = lookup(&by_name, name) else {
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
        let (condition, spelling) = &rules[i];
        if let Some(out) = originals.as_deref_mut() {
            out.push(spelling.clone());
        }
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
    copies: &[Option<String>],
    max: usize,
) -> Result<Splice> {
    let mut markup = String::new();
    cf::validate_conditional_formats(formats)?;
    for (format, original) in formats.iter().zip(copies) {
        cf::write_format(&mut markup, format, None, std::slice::from_ref(original));
    }
    predicates::check(&markup, formats)?;
    super::insert_formats(xml, spans, table, container, markup, true, max)
}

pub(crate) enum Insert {
    Rows(u32),
    Column,
}

#[cold]
pub(crate) fn source<'a>(
    package: &Archive,
    bytes: &'a [u8],
    sheet: &str,
    max: usize,
    insertions: Option<Insert>,
) -> Result<Cow<'a, [u8]>> {
    let xml = package.content_xml();
    if xml.contains(":map") {
        let spans = scan(xml)?;
        let (table, container, catalog) = format_spans(xml, &spans, sheet)?;
        if let Some(insert) = insertions
            && !catalog.is_empty()
        {
            let grid = super::layout::shift::Grid {
                package,
                xml,
                spans: &spans,
                table,
                sheet,
            };
            let edits = grid::make_space(&grid, insert)?;
            if !edits.is_empty() {
                return Ok(Cow::Owned(splice_sheet(bytes, edits, max)?));
            }
        }
        if catalog.is_empty() {
            let mut copies = Vec::new();
            let formats = imported(xml, &spans, table, sheet, Some(&mut copies))?;
            if !formats.is_empty() {
                let edit = promote(xml, &spans, table, container, &formats, &copies, max)?;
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
    owners: Vec<usize>,
    origins: Vec<usize>,
}

// Ordered condition spans accompany the semantic keys. An equal
// predicate can occur twice on a cell with different source spellings.
#[derive(Default, Clone)]
struct Assignment {
    keys: String,
    origins: Vec<usize>,
}

// Normalize Calc's display names, optional formula prefix and absolute
// address spelling before comparing a map to the desired rule.
#[cold]
fn map_key(rule: &cf::Condition, names: &BTreeMap<String, String>) -> Option<String> {
    let test = expression(&rule.condition)?;
    let name = lookup(names, &rule.apply_style_name).unwrap_or(&rule.apply_style_name);
    let base = rule.base_cell_address.as_deref().unwrap_or("");
    let normalized = parse_address(base).and_then(|(sheet, rect)| Some(address(&sheet?, rect)));
    let base = normalized.as_deref().unwrap_or(base);
    // Both separators are forbidden in XML. Each ordered occurrence is
    // represented by its three decoded fields, independent of serialization.
    Some(format!("\x01{test}\0{name}\0{base}\x01"))
}

fn write_maps(
    assignment: &Assignment,
    bind: bool,
    xml: &str,
    spans: &[Span],
    origin: Option<usize>,
) -> Result<String> {
    let mut out = String::new();
    let local = origin.map_or_else(Vec::new, |i| super::drawing::direct(spans, i, STYLE, "map"));
    for (position, key) in assignment
        .keys
        .split('\x01')
        .filter(|k| !k.is_empty())
        .enumerate()
    {
        let mut fields = key.split('\0');
        let test = fields.next().unwrap_or_default();
        let style = fields.next().unwrap_or_default();
        let base = fields.next().unwrap_or_default();
        out.push_str("<style:map");
        if bind {
            cf::write_attribute(&mut out, "xmlns:of", litchi_odf_common::namespace::OFNS);
        }
        let calc = assignment.origins.get(position).map(|&i| &spans[i]);
        let map = local
            .get(position)
            .filter(|_| calc.is_none() || local.len() == assignment.origins.len())
            .map(|&i| &spans[i]);
        if let Some(quoted) = predicates::for_map(xml, map, calc, test)? {
            out.push_str(" style:condition=");
            out.push_str(&quoted);
        } else {
            cf::write_attribute(&mut out, "style:condition", &format!("of:{test}"));
        }
        cf::write_attribute(&mut out, "style:apply-style-name", style);
        if !base.is_empty() {
            cf::write_attribute(&mut out, "style:base-cell-address", base);
        }
        out.push_str("/>");
    }
    Ok(out)
}

impl Rules {
    fn push(&mut self, format: &Format, names: &BTreeMap<String, String>, origins: &[usize]) {
        let mut origins = origins.iter();
        for rule in &format.rules {
            let cf::Rule::Condition(rule) = rule else {
                continue;
            };
            let origin = origins.next();
            if lookup(names, &rule.apply_style_name).is_none() {
                continue;
            }
            let Some(map) = map_key(rule, names) else {
                continue;
            };
            for target in &format.target_range_addresses {
                if let Some((_, rect)) = parse_address(target) {
                    self.ranges.push((rect, self.maps.len()));
                }
            }
            self.maps.push(map);
            if let Some(&i) = origin {
                self.origins.push(i);
            }
        }
    }
}

/// Report only the current request and assignments lost in this edit.
/// A sheet can already contain unrelated rules that Calc alone displays.
#[derive(Default, Clone, Debug)]
pub(crate) struct Projection {
    pub(crate) skipped: bool,
    pub(crate) displaced: String,
}

impl Projection {
    pub(crate) fn merge(&mut self, other: Self) {
        self.skipped |= other.skipped;
        if !other.displaced.is_empty() {
            if !self.displaced.is_empty() {
                self.displaced.push_str(", ");
            }
            self.displaced.push_str(&other.displaced);
        }
    }

    // Inspect coverage only on overflow. A replacement or deletion must
    // account for the old occurrence too, even though it can no longer
    // displace a rule at its former position.
    #[cold]
    fn lost(
        &mut self,
        grid: &super::layout::shift::Grid<'_>,
        rules: &Rules,
        cutoff: usize,
        names: &BTreeMap<String, String>,
        styles: &mut styles::Styles,
        update: &Update<'_>,
    ) -> Result<()> {
        use super::column_letters;
        let covered = if let Update::Sheet(_, changed, Some(old)) = update {
            let mut prior = Rules::default();
            let mut removed = 0..0;
            for (pos, &i) in old.formats.iter().enumerate() {
                let start = prior.ranges.len();
                prior.push(&parse_format(old.xml, old.spans, i)?, names, &[]);
                if pos == changed.start {
                    removed = start..prior.ranges.len();
                }
            }
            let mut covered = grid::coverage(grid, &prior, styles)?;
            // All unchanged ranges keep their relative position. Newly
            // requested ranges get the ordinary skipped-rule warning.
            let added = rules
                .ranges
                .iter()
                .filter(|&&(_, i)| changed.contains(&rules.owners[i]))
                .count();
            covered.splice(removed, std::iter::repeat_n(false, added));
            covered
        } else {
            grid::coverage(grid, rules, styles)?
        };
        for (&((top, left, bottom, right), i), mapped) in rules.ranges.iter().zip(covered) {
            if i < cutoff || !mapped {
                continue;
            }
            let Some(&index) = rules.owners.get(i) else {
                continue;
            };
            if !self.displaced.is_empty() {
                self.displaced.push_str(", ");
            }
            self.displaced.push_str(&format!(
                "/{}/cf[{}] ({}{}:{}{})",
                grid.sheet,
                index + 1,
                column_letters(left),
                top + 1,
                column_letters(right),
                bottom + 1
            ));
        }
        Ok(())
    }
}

// Borrow the original sheet scan for the rare overflow check.
pub(crate) struct Original<'a> {
    pub(super) xml: &'a str,
    pub(super) spans: &'a [Span],
    pub(super) formats: &'a [usize],
    pub(super) retired: &'a [String],
}

// Clear the map before checking whether its named style can go. This also
// makes deleting the last map-only rule observable, even though promoting
// it and dropping its extension leave identical sheet markup.
pub(super) fn edited(
    bytes: Vec<u8>,
    sheet: &str,
    max: usize,
    affected: Range<usize>,
    original: Original<'_>,
    notice: &mut Projection,
) -> Result<Vec<u8>> {
    let package = Archive::from_bytes(bytes)?;
    Ok(refresh(
        &package,
        &package,
        max,
        Update::Sheet(sheet, affected, Some(original)),
        notice,
    )?
    .unwrap_or_else(|| package.into_bytes()))
}

pub(crate) enum Update<'a> {
    Changed(&'a dyn Fn(&str) -> Option<Range<usize>>),
    Sheet(&'a str, Range<usize>, Option<Original<'a>>),
    Reconcile(&'a str),
}

// The staged Calc catalog is the requested edit. Projection may only
// change the grid and automatic styles. Check its actual output, including
// the fallback path, before the caller can publish either representation.
struct Request<'a> {
    xml: &'a str,
    spans: &'a [Span],
    cells: Vec<(Rect, usize)>,
    position: usize,
    sheet: String,
    catalog: &'a str,
    rules: Rules,
    cutoff: usize,
}

fn catalog<'a>(xml: &'a str, spans: &[Span], container: Option<usize>) -> &'a str {
    container.map_or("", |i| &xml[spans[i].start..spans[i].end])
}

#[cold]
fn verify(
    package: &Archive,
    requests: &[Request<'_>],
    names: &BTreeMap<String, String>,
) -> Result<()> {
    let xml = package.content_xml();
    let spans = scan(xml)?;
    let mut styles = styles::Styles::read(xml, &spans, names)?;
    let tables = children(&spans, spreadsheet(&spans)?, TABLE, "table");
    for request in requests {
        let sheet = &request.sheet;
        let Some(&table) = tables.get(request.position) else {
            return super::invalid(format!("ODS conditional formatting lost sheet {sheet}"));
        };
        let containers = super::drawing::direct(&spans, table, CALCEXT, "conditional-formats");
        if attribute(xml, &spans[table], b"table:name")?.as_ref() != Some(sheet)
            || containers.len() > 1
            || catalog(xml, &spans, containers.first().copied()) != request.catalog
        {
            return super::invalid(format!(
                "ODS conditional rules on {sheet} changed during projection"
            ));
        }
        let grid = super::layout::shift::Grid {
            package,
            xml,
            spans: &spans,
            table,
            sheet,
        };
        grid::check(&grid, request, &mut styles)?;
    }
    Ok(())
}

fn common_styles<'a>(
    package: &'a Archive,
    names: &mut BTreeMap<String, String>,
) -> Result<Option<(&'a str, Vec<Span>)>> {
    let mut shared = None;
    if let Some(styles) = package.styles_xml() {
        let common = scan(styles)?;
        for i in 0..common.len() {
            if let Some(name) = cell_style(styles, &common, i)? {
                if let Some(display) = attribute(styles, &common[i], b"style:display-name")? {
                    names.insert(display, name.clone());
                }
                names.insert(name.clone(), name);
            }
        }
        if styles.contains(":map") {
            shared = Some((styles, common));
        }
    }
    Ok(shared)
}

#[cold]
pub(crate) fn refresh(
    package: &Archive,
    before: &Archive,
    max: usize,
    update: Update<'_>,
    notice: &mut Projection,
) -> Result<Option<Vec<u8>>> {
    let xml = package.content_xml();
    let old = before.content_xml();
    if !xml.contains(":conditional-format")
        && !old.contains(":conditional-format")
        && !old.contains(":map")
        && !matches!(update, Update::Sheet(_, _, Some(_)))
    {
        return Ok(None);
    }
    let spans = scan(xml)?;
    let mut names = BTreeMap::new();
    let shared = common_styles(package, &mut names)?;
    let mut styles = styles::Styles::read(xml, &spans, &names)?;
    styles.reserve_users(package)?;
    if let Some((part, common)) = shared {
        styles.retain_shared(part, &common, &names)?;
    }
    let mut edits = Plan::default();
    let tables = children(&spans, spreadsheet(&spans)?, TABLE, "table");
    if let Update::Sheet(sheet, ..) = &update {
        styles.prepare_sheet(xml, &spans, &tables, sheet, &names)?;
    }
    let mut requests = Vec::new();
    let mut originals = BTreeMap::new();
    let previous = if matches!(update, Update::Changed(_))
        && (tables.len() > 1
            || old.contains(":map")
                && !spans
                    .iter()
                    .any(|s| is_element(s, CALCEXT, "conditional-format")))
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
    for (position, table) in tables.into_iter().enumerate() {
        let Some(sheet) = attribute(xml, &spans[table], b"table:name")? else {
            continue;
        };
        let existing = previous.as_deref().and_then(|prev| {
            let index = *lookup(&originals, &sheet)?;
            Some((prev, index))
        });
        let ignore = match update {
            Update::Sheet(name, ..) | Update::Reconcile(name) => name != sheet,
            Update::Changed(_) => existing.is_some_and(|(prev, i)| {
                old[prev[i].start..prev[i].end] == xml[spans[table].start..spans[table].end]
            }),
        };
        if ignore {
            if !matches!(update, Update::Sheet(..)) {
                styles.sheet_references(xml, &spans, table, true)?;
            }
            continue;
        }
        let mut rules = Rules::default();
        let containers = super::drawing::direct(&spans, table, CALCEXT, "conditional-formats");
        // Rule positions and map positions differ when a Calc-only rule
        // precedes a supported comparison. Track the last map needed by
        // this request before the grid applies its sheet-wide cutoff.
        let affected = match &update {
            Update::Sheet(_, range, _) => Some(range.clone()),
            Update::Reconcile(_) => None,
            Update::Changed(explicit) => explicit(&sheet),
        };
        let mut needed = 0;
        let mut declared = 0;
        for &container in &containers {
            for i in super::drawing::direct(&spans, container, CALCEXT, "conditional-format") {
                let before = rules.maps.len();
                let origins = super::drawing::direct(&spans, i, CALCEXT, "condition");
                rules.push(&parse_format(xml, &spans, i)?, &names, &origins);
                rules.owners.resize(rules.maps.len(), declared);
                if affected.as_ref().is_some_and(|r| r.contains(&declared)) {
                    needed = rules.maps.len();
                    notice.skipped |= before == needed;
                }
                declared += 1;
            }
        }
        if declared == 0 && affected.is_none() {
            let Some((prev, index)) = existing else {
                styles.sheet_references(xml, &spans, table, true)?;
                continue;
            };
            if super::drawing::direct(prev, index, CALCEXT, "conditional-formats")
                .iter()
                .all(|&c| super::drawing::direct(prev, c, CALCEXT, "conditional-format").is_empty())
            {
                let mut copies = Vec::new();
                let formats = imported(old, prev, index, &sheet, Some(&mut copies))?;
                if formats.is_empty() {
                    styles.sheet_references(xml, &spans, table, true)?;
                    continue;
                }
                let (range, markup) = promote(
                    xml,
                    &spans,
                    table,
                    containers.first().copied(),
                    &formats,
                    &copies,
                    max,
                )?;
                edits.edits.push((range, Fragment::markup(markup)?));
                for format in &formats {
                    rules.push(format, &names, &[]);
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
        if affected.is_some() || matches!(update, Update::Reconcile(_)) {
            edits.cells = Some(Vec::new());
        }
        let cutoff = grid::project(
            &grid,
            &rules,
            &mut styles,
            &mut edits,
            matches!(update, Update::Reconcile(_)),
        )?;
        notice.skipped |= needed > cutoff;
        if cutoff < rules.maps.len() && xml.contains(":map") {
            notice.lost(&grid, &rules, cutoff, &names, &mut styles, &update)?;
        }
        if let Some(cells) = edits.cells.take() {
            requests.push(Request {
                cells,
                xml,
                spans: &spans,
                position,
                sheet,
                catalog: catalog(xml, &spans, containers.first().copied()),
                rules,
                cutoff,
            });
        }
    }
    if matches!(update, Update::Reconcile(_)) && !styles.inconsistent {
        return Ok(None);
    }
    styles.finish(package, old, &spans, &mut edits)?;
    let mut result = edits.publish(package, max)?;
    if let Update::Sheet(_, _, Some(original)) = &update
        && !original.retired.is_empty()
    {
        let source = package.shared_bytes_owner();
        result = Some(super::drop_unused_styles(
            result.as_deref().unwrap_or(&source),
            original.retired,
            max,
        )?);
    }
    if requests.is_empty() {
        return Ok(result);
    }
    let candidate = result.map(Archive::from_bytes).transpose()?;
    let final_package = candidate.as_ref().unwrap_or(package);
    if final_package.styles_xml() != package.styles_xml() {
        names.clear();
        common_styles(final_package, &mut names)?;
    }
    verify(final_package, &requests, &names)?;
    Ok(candidate.map(Archive::into_bytes))
}
