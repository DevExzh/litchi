//! Namespace-aware source spans for the grid and its reference carriers.

use super::body::{self, Edits, RangeKind, Up};
use super::{Change, GridResult, INVALID, Shift, guard};
use super::{markup, rules::Rule};
use litchi_sheet::{Cell, Rect};
use quick_xml::{NsReader, events::Event};

mod columns;

// Match element names as strings so long names can use one comparison.
#[inline(never)]
fn name_of(local: &[u8]) -> GridResult<&str> {
    std::str::from_utf8(local).map_err(|_| INVALID)
}

#[inline(never)]
fn field(xml: &str, span: std::ops::Range<usize>) -> &str {
    &xml[span]
}

struct Attributes<'a> {
    xml: &'a str,
    start: usize,
    end: usize,
    empty: bool,
    tag: &'a quick_xml::events::BytesStart<'a>,
}

impl Attributes<'_> {
    #[inline(never)]
    fn span(&self, key: &[u8]) -> GridResult<std::ops::Range<usize>> {
        guard::attribute(self.xml.as_bytes(), self.start, self.tag, key).map_err(|_| INVALID)
    }

    #[inline(never)]
    fn value(&self, key: &[u8]) -> GridResult<&str> {
        Ok(field(self.xml, self.span(key)?))
    }
}

pub(super) fn rewrite(
    bytes: &[u8],
    shift: Shift<'_>,
    change: Option<(Change<'_>, bool)>,
    sheet: &str,
    index: usize,
    workbook: bool,
) -> crate::Result<Option<Vec<u8>>> {
    let Edits(edits) =
        scan(bytes, shift, change, sheet, index, workbook).map_err(super::unsupported)?;
    if edits.is_empty() {
        return Ok(None);
    }
    super::splice(bytes, edits).map(Some)
}

#[inline(never)]
fn number(value: &str) -> GridResult<u32> {
    value
        .parse::<u32>()
        .ok()
        .and_then(|n| n.checked_sub(1))
        .ok_or(INVALID)
}

// Keep errors compact during the scan. Convert a refusal to the package
// error once at the edit boundary.
#[cold]
fn scan(
    bytes: &[u8],
    shift: Shift<'_>,
    change: Option<(Change<'_>, bool)>,
    sheet: &str,
    index: usize,
    workbook: bool,
) -> GridResult<Edits> {
    let xml = std::str::from_utf8(bytes).map_err(|_| INVALID)?;
    let mut reader = NsReader::from_reader(bytes);
    let mut edits = Edits::default();
    let steps = [(
        shift,
        super::rules::Offsets {
            defined: workbook,
            ..Default::default()
        },
    )];
    let mut depth = 0usize;
    let mut prefix = "";
    let objects = change.is_some_and(|(_, objects)| objects);
    let change = change.map(|(c, _)| c);
    let mut pending = change.filter(|_| shift.insert);
    let mut default_width = crate::column::Width::sheet_default(None, None);
    let mut extent: Option<Rect> = None;
    let mut merge_cuts = Vec::new();
    #[inline(never)]
    fn include(extent: &mut Option<Rect>, rect: Rect) {
        *extent = Some(extent.map_or(rect, |a| a.union(rect)));
    }
    if let Some(Change::Rows(at, lines)) = change {
        for (i, line) in lines.iter().enumerate().filter(|(_, l)| l.cells > 0) {
            let r = at + i as u32;
            include(
                &mut extent,
                Rect::new(Cell::at(r, 0).map_err(|_| INVALID)?, r + 1, line.cells)
                    .map_err(|_| INVALID)?,
            );
        }
    }
    let mut dimension = None;
    let mut group: Option<(usize, std::ops::Range<usize>, usize)> = None;
    let mut kept = 0;
    let mut spans = Vec::new();
    let mut row = None;
    let mut column = None;
    let mut breaks = false;
    let mut data = false;
    let mut formula = None;
    let mut filter_name = None;
    let mut rule: Option<Rule> = None;
    let mut extended = false;
    let selected = change.is_some();
    let order = change.and(shift.order());
    let mut records = super::order::Records::default();
    let mut frozen_at_insert = false;
    let mut frozen_at_cut = false;
    let mut drop_at = None;
    let mut moving = None;
    let mut up = Up::default();
    let band = change.and(shift.band);
    let mut last_in_band = None;
    loop {
        let start = bytes.len() - reader.get_ref().len();
        let (ns, event) = reader.read_resolved_event().map_err(|_| INVALID)?;
        let empty = matches!(event, Event::Empty(_));
        let mut foreign = false;
        let tag = match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let ns = guard::bound(ns);
                if guard::main_namespace(ns).is_none() {
                    let local = tag.local_name();
                    if workbook
                        && depth == 1
                        && !empty
                        && local.as_ref() == b"AlternateContent"
                        && ns == guard::MC
                    {
                        guard::direct(&tag).map_err(|_| INVALID)?;
                        guard::folder_choice(&mut reader, false)
                            .map_err(|_| "unsupported workbook alternate content")?;
                        continue;
                    }
                    if (shift.band.is_some() || objects || !selected)
                        && !workbook
                        && ns == guard::MC
                        && local.as_ref() == b"AlternateContent"
                        && !empty
                    {
                        let reason = "cannot check controls or OLE links in alternate content";
                        reader.read_to_end(tag.name()).map_err(|_| reason)?;
                        let body = &bytes[start..bytes.len() - reader.get_ref().len()];
                        if memchr::memmem::find(body, b"controls").is_none()
                            && (selected || memchr::memmem::find(body, b"oleObject").is_none())
                        {
                            return Err(reason);
                        }
                        if (objects || !selected)
                            && depth == 1
                            && memchr::memmem::find(body, b"controls").is_some()
                        {
                            shift.control_links(body, sheet, selected, &mut edits, start)?;
                        } else {
                            shift
                                .links(body, sheet, Some(selected))
                                .map_err(|_| reason)?;
                        }
                        continue;
                    }
                    if shift.band.is_some()
                        && ns == guard::X14
                        && local.as_ref() == b"dxf"
                        && !empty
                    {
                        // Differential formatting contains style properties only.
                        reader.read_to_end(tag.name()).map_err(|_| INVALID)?;
                        continue;
                    }
                    markup::extension(ns, local.as_ref(), workbook, empty)?;
                    foreign = true;
                }
                tag
            },
            Event::End(tag) => {
                depth = depth.checked_sub(1).ok_or(INVALID)?;
                let end = bytes.len() - reader.get_ref().len();
                if let Some((from, local)) = formula.take() {
                    if let Some(rule) = &mut rule {
                        if tag.local_name().as_ref() == b"sqref" {
                            if !rule.area.is_empty() {
                                return Err(INVALID);
                            }
                            rule.area = from..start;
                        } else {
                            rule.formulas.push(from..start);
                        }
                    } else {
                        let before = edits.0.len();
                        edits.formula(xml, from..start, &steps, sheet, local)?;
                        if let Some(begin) = filter_name.take()
                            && let Some((_, result)) = edits.0.get(before)
                            && result.ends_with("!#REF!")
                        {
                            edits.0.truncate(before);
                            edits.remove(begin..end);
                        }
                    }
                    continue;
                }
                let local = tag.local_name();
                let name = name_of(local.as_ref())?;
                if let Some(order) = order {
                    if name == if shift.rows { "row" } else { "c" } {
                        records.end(order, xml, end, &mut edits)?;
                    }
                    if name == if shift.rows { "sheetData" } else { "row" } {
                        records.finish(&mut edits);
                    }
                    if name == "cols" {
                        records.finish_columns(&mut edits);
                    }
                }
                match name {
                    "extLst" => extended = false,
                    "dataValidation" | "conditionalFormatting" if rule.is_some() => {
                        if rule
                            .take()
                            .ok_or(INVALID)?
                            .finish(xml, end, shift, sheet, change, &mut edits)?
                        {
                            kept += 1;
                        }
                    },
                    group_name @ ("protectedRanges" | "ignoredErrors")
                        if selected
                            && (group_name == "protectedRanges"
                                || order.is_some()
                                || band.is_some()) =>
                    {
                        let (begin, _, checkpoint) = group.take().ok_or(INVALID)?;
                        if kept == 0 {
                            edits.0.truncate(checkpoint);
                            edits.remove(begin..end);
                        }
                    },
                    "mergeCells" | "dataValidations" | "hyperlinks" | "conditionalFormattings"
                        if selected =>
                    {
                        let (begin, count, checkpoint) = group.take().ok_or(INVALID)?;
                        if kept == 0 {
                            edits.0.truncate(checkpoint);
                            edits.remove(begin..end);
                        } else if !count.is_empty() {
                            edits.replace(xml, count, kept.to_string());
                        }
                    },
                    "sheetData" if shift.rows => {
                        if let Some(lines) = pending.take() {
                            edits.insert(start, lines, prefix, default_width);
                        }
                    },
                    "cols" if !shift.rows => {
                        if let Some(lines) = pending.take() {
                            edits.insert(start, lines, prefix, default_width);
                        }
                    },
                    "c" => {
                        if let Some((begin, address, dest)) = moving.take() {
                            up.take(xml, begin..end, address, dest, prefix, &mut edits)?;
                        }
                        if band.is_some()
                            && shift.rows
                            && column < band.map(|a| a.start().column().get())
                        {
                            up.before_band(end)?;
                        }
                    },
                    _ => {},
                }
                if let Some((level, begin)) = drop_at
                    && level == depth
                {
                    edits.remove(begin..end);
                    drop_at = None;
                }
                continue;
            },
            Event::Eof if depth == 0 && pending.is_none() => break,
            Event::Eof | Event::DocType(_) => return Err(INVALID),
            _ => continue,
        };
        if formula.is_some() {
            return Err("formula contains nested XML markup");
        }
        let end = bytes.len() - reader.get_ref().len();
        let local = tag.local_name();
        let name = name_of(local.as_ref())?;
        guard::direct(&tag).map_err(|_| INVALID)?;
        let attr = Attributes {
            xml,
            start,
            end,
            empty,
            tag: &tag,
        };
        if depth == 0 {
            if name != if workbook { "workbook" } else { "worksheet" } {
                return Err(INVALID);
            }
            if let Some(p) = tag.name().prefix() {
                // The source slice also accounts for a possible byte order mark.
                let from = end
                    .checked_sub(tag.as_ref().len() + 1 + usize::from(empty))
                    .ok_or(INVALID)?;
                prefix = xml.get(from..from + p.as_ref().len() + 1).ok_or(INVALID)?;
            }
        }
        if shift.band.is_none() && name == "calcPr" && attr.value(b"refMode")? == "R1C1" {
            return Err("cannot shift R1C1 formulas");
        }
        if name == "extLst" {
            if extended {
                return Err("nested extension list");
            }
            extended = !empty;
        } else if extended && !foreign && name != "ext" && rule.is_none() {
            return Err("unsupported extension child");
        }
        if selected && name == "sqref" && rule.is_none() {
            return Err("unowned extension range");
        }

        if name == "ext" && extended {
            let uri = attr.value(b"uri")?;
            if !workbook
                && shift.band.is_some()
                && uri.eq_ignore_ascii_case(crate::sheet::sparklines::SPARKLINE_EXT_URI)
            {
                let reason = "cannot shift a sparkline source or location";
                if empty {
                    return Err(reason);
                }
                reader.read_to_end(tag.name()).map_err(|_| reason)?;
                shift
                    .links(
                        &bytes[start..bytes.len() - reader.get_ref().len()],
                        sheet,
                        Some(selected),
                    )
                    .map_err(|_| reason)?;
                continue;
            }
            if shift.band.is_some() && markup::identifiers(uri, workbook) {
                if !empty {
                    reader
                        .read_to_end(tag.name())
                        .map_err(|_| "unreadable workbook or sheet extension")?;
                }
                continue;
            }
            markup::uri(uri, workbook)?;
        }
        if !foreign && name == "ext" && !extended {
            return Err("unsupported extension");
        }
        if name == "controls" && (objects || !selected) && depth == 1 && !workbook && !empty {
            let reason = "cannot shift worksheet control links. Check the controls in Excel first";
            reader.read_to_end(tag.name()).map_err(|_| reason)?;
            shift.control_links(
                &bytes[start..bytes.len() - reader.get_ref().len()],
                sheet,
                selected,
                &mut edits,
                start,
            )?;
            continue;
        }
        if name == "oleObjects" && depth == 1 && !workbook && (objects || !selected)
            || name == "controls" && !selected && shift.band.is_some()
        {
            if empty {
                continue;
            }
            let reason = if name == "controls" {
                "cannot check worksheet control links"
            } else {
                "cannot shift worksheet OLE links"
            };
            reader.read_to_end(tag.name()).map_err(|_| reason)?;
            shift
                .check_links(
                    &bytes[start..bytes.len() - reader.get_ref().len()],
                    sheet,
                    Some(selected),
                    false,
                )
                .map_err(|_| reason)?;
            continue;
        }
        // Excel keeps the saved selection, filters and page breaks at their
        // original addresses. Only the live view follows a grid edit.
        if name == "customSheetViews" && depth == 1 && !workbook {
            if !empty {
                reader
                    .read_to_end(tag.name())
                    .map_err(|_| "unreadable custom sheet view")?;
            }
            continue;
        }
        // Views and watches use coordinates local to their owning sheet.
        const BLOCKED: &str = "oleSize oleObjects oleObject controls controlPr objectPr \
            scenarios inputCells dataConsolidate customSheetViews customSheetView dataRef \
            webPublishItem cellWatch cellSmartTags pivotSelection";
        if name.len() >= 7
            && let Some(reason) = BLOCKED.split_ascii_whitespace().find(|&key| key == name)
        {
            match name {
                "oleSize" | "dataConsolidate" if shift.band.is_some() => {},
                "dataRef" if shift.band.is_some() => {
                    let reason = "cell shift may affect a data consolidation source";
                    let source =
                        quick_xml::escape::unescape(attr.value(b"sheet")?).map_err(|_| reason)?;
                    let rect = Rect::from_a1(attr.value(b"ref")?).map_err(|_| reason)?;
                    if (source.is_empty() || crate::sheet::equivalent(&source, sheet))
                        && shift.intact(rect, reason)?
                    {
                        return Err(reason);
                    }
                },
                "scenarios" | "inputCells" | "customSheetViews" | "customSheetView"
                | "cellWatch" | "cellSmartTags" | "pivotSelection"
                    if shift.band.is_some() && !selected => {},
                "scenarios" if band.is_some() => {},
                "cellWatch" | "inputCells" if band.is_some() => {
                    let cell = Cell::from_a1(attr.value(b"r")?).map_err(|_| reason)?;
                    let (r, c) = (cell.row().get(), cell.column().get());
                    if shift.moves((r, c, r, c)) {
                        return Err(reason);
                    }
                },
                _ => return Err(reason),
            }
        }
        if name == "row"
            && band.is_some()
            && shift.rows
            && tag.attributes_raw().windows(5).any(|w| w == b"xmlns")
        {
            return Err("cannot move cells between row-local XML namespaces");
        }
        if band.is_some()
            && !shift.live.is_empty()
            && (matches!(
                name,
                "conditionalFormatting"
                    | "dataValidation"
                    | "mergeCell"
                    | "autoFilter"
                    | "sortState"
                    | "hyperlink"
                    | "protectedRange"
                    | "ignoredError"
            ) || name == "f" && !matches!(attr.value(b"t")?, "" | "normal"))
        {
            return Err("worksheet metadata needs individual shifts");
        }
        if name == "f"
            && (!matches!(attr.value(b"t")?, "" | "normal")
                || !attr.value(b"ref")?.is_empty()
                || !attr.value(b"r1")?.is_empty()
                || !attr.value(b"r2")?.is_empty())
        {
            match attr.value(b"t")? {
                "shared" if shift.is_cut() => {
                    // Groups that needed changes were expanded before this scan.
                    depth += usize::from(!empty);
                    continue;
                },
                "array" | "dataTable" if shift.is_cut() => {
                    if selected {
                        let range = attr.span(b"ref")?;
                        let raw = field(xml, range.clone());
                        let area =
                            Rect::from_a1(raw).map_err(|_| "invalid array or data-table range")?;
                        let reason = "cell shift would split an array or data-table formula";
                        if shift.intact(area, reason)? {
                            let (new, _) = shift.ranges(raw, RangeKind::Cells)?;
                            if !new.is_empty() {
                                let moved = Rect::from_a1(&new).map_err(|_| INVALID)?;
                                if moved.rows() != area.rows() || moved.columns() != area.columns()
                                {
                                    return Err(reason);
                                }
                                edits.replace(xml, range, new);
                            }
                        }
                        if drop_at.is_none() || moving.is_some() {
                            for key in [b"r1", b"r2"] {
                                let span = attr.span(key)?;
                                if !span.is_empty() {
                                    let (new, _) =
                                        shift.ranges(field(xml, span.clone()), RangeKind::Cells)?;
                                    if new.is_empty() {
                                        return Err("cell shift deletes a data-table input");
                                    }
                                    edits.replace(xml, span, new);
                                }
                            }
                        }
                    }
                },
                _ => return Err("cannot shift shared, array or data-table formulas"),
            }
        }
        let mut remove = false;
        if (selected || (!workbook && shift.is_cut()))
            && matches!(name, "conditionalFormatting" | "dataValidation")
        {
            if rule.is_some() {
                return Err(INVALID);
            }
            let current = Rule {
                validation: name == "dataValidation",
                start,
                area: attr.span(b"sqref")?,
                formulas: Vec::new(),
            };
            if empty {
                if current.finish(xml, end, shift, sheet, change, &mut edits)? {
                    kept += 1;
                }
            } else {
                rule = Some(current);
                depth += 1;
            }
            continue;
        }
        if name == "cfvo" {
            let val = attr.span(b"val")?;
            if !val.is_empty() && field(xml, val.clone()).parse::<f64>().is_err() {
                if let Some(rule) = &mut rule {
                    rule.formulas.push(val);
                } else {
                    edits.formula(xml, val, &steps, sheet, Some(selected))?;
                }
            }
        }
        if matches!(
            name,
            "f" | "formula" | "formula1" | "formula2" | "definedName"
        ) && (!foreign || name == "f")
            || (name == "sqref" && rule.is_some())
        {
            if empty {
                continue;
            }
            let local = if workbook {
                attr.value(b"localSheetId")?
                    .parse::<usize>()
                    .ok()
                    .map(|i| i == index)
            } else {
                Some(selected)
            };
            if drop_at.is_none() || moving.is_some() {
                if shift.band.is_some()
                    && local == Some(true)
                    && name == "definedName"
                    && attr
                        .value(b"name")?
                        .eq_ignore_ascii_case("_xlnm._FilterDatabase")
                {
                    filter_name = Some(start);
                }
                formula = Some((end, local));
            }
            depth += 1;
            continue;
        }
        if name == "hyperlink" {
            if selected {
                let span = attr.span(b"ref")?;
                let input = field(xml, span.clone());
                let (dest, _) = shift.ranges(input, RangeKind::Reference)?;
                remove = dest.is_empty();
                if !remove {
                    kept += 1;
                    edits.replace(xml, span, dest);
                }
            }
            // Excel moves the hyperlink itself but preserves the literal destination.
            if !remove && !shift.is_cut() {
                let loc = attr.span(b"location")?;
                if !loc.is_empty() {
                    edits.formula(xml, loc, &steps, sheet, Some(selected))?;
                }
            }
        }
        if selected && drop_at.is_none() {
            match name {
                "sheetProtection" if !matches!(attr.value(b"sheet")?, "0" | "false") => {
                    return Err("worksheet protection prevents shifting cells");
                },
                "sheetFormatPr" if depth == 1 => {
                    default_width = crate::column::Width::sheet_default(
                        attr.value(b"baseColWidth")?.parse().ok(),
                        attr.value(b"defaultColWidth")?.parse().ok(),
                    );
                },
                "sheetData" => {
                    if std::mem::replace(&mut data, true) || depth != 1 {
                        return Err(INVALID);
                    }
                    if let Some(change) = pending
                        && (!shift.rows || empty)
                    {
                        let body = body::inserted(change, prefix, default_width);
                        if shift.rows {
                            edits.push((end - 2..end, format!(">{body}</{prefix}sheetData>")));
                        } else {
                            edits.push((
                                start..start,
                                format!("<{prefix}cols>{body}</{prefix}cols>"),
                            ));
                        }
                        pending = None;
                    }
                },
                "row" => {
                    let r = attr.span(b"r")?;
                    let n = number(field(xml, r.clone()))?;
                    if !data
                        || depth != 2
                        || n >= litchi_sheet::ROWS
                        || row.is_some_and(|prev| prev >= n)
                    {
                        return Err(INVALID);
                    }
                    if !shift.rows || band.is_some() {
                        let span = attr.span(b"spans")?;
                        if !span.is_empty() {
                            // The checked unqualified attribute ends immediately
                            // after its closing quote, including with padded '='.
                            let key = xml[start..span.start].rfind("spans").ok_or(INVALID)?;
                            spans.push(start + key..span.end + 1);
                        }
                    }
                    if shift.rows
                        && let Some(order) = order
                    {
                        records.start(order, n, start);
                    }
                    row = Some(n);
                    column = None;
                    if band.is_some() && shift.rows {
                        up.row(n, start, end, empty);
                    } else if shift.rows {
                        if n >= shift.at
                            && let Some(lines) = pending.take()
                        {
                            edits.insert(start, lines, prefix, default_width);
                        }
                        match shift.point(n) {
                            None => remove = true,
                            Some(dest) if dest >= shift.limit() => return Err(INVALID),
                            Some(dest) if n != dest => edits.number(r, dest),
                            _ => {},
                        }
                    }
                },
                "c" => {
                    let r = attr.span(b"r")?;
                    let mut cell = Cell::from_a1(field(xml, r.clone())).map_err(|_| INVALID)?;
                    let (i, j) = (cell.row().get(), cell.column().get());
                    if depth != 3 || row != Some(i) || column.is_some_and(|prev| prev >= j) {
                        return Err(INVALID);
                    }
                    if !shift.rows
                        && let Some(order) = order
                    {
                        records.start(order, j, start);
                    }
                    column = Some(j);
                    let affected = band.is_none_or(|a| {
                        if shift.rows {
                            (a.start().column().get()..a.end().1).contains(&j)
                        } else {
                            (a.start().row().get()..a.end().0).contains(&i)
                        }
                    });
                    let n = if shift.rows { i } else { j };
                    if affected && !shift.live.is_empty() && band.is_some() {
                        last_in_band = Some(last_in_band.map_or(n, |last: u32| last.max(n)));
                    }
                    let dest = if affected { shift.point(n) } else { Some(n) };
                    if affected && shift.rows && !shift.cuts.is_empty() {
                        let stop = dest.unwrap_or_else(|| shift.cuts[n as usize].position);
                        up.visit(stop, n);
                    }
                    if let Some(dest) = dest {
                        if n != dest {
                            cell = if shift.rows {
                                Cell::at(dest, j)
                            } else {
                                Cell::at(i, dest)
                            }
                            .map_err(|_| INVALID)?;
                            if band.is_some() && shift.rows {
                                if empty {
                                    up.take(xml, start..end, r, cell, prefix, &mut edits)?;
                                } else {
                                    moving = Some((start, r, cell));
                                }
                                remove = true;
                            } else {
                                edits.push((r, cell.a1()));
                            }
                        } else if empty
                            && shift.rows
                            && band.is_some_and(|a| j < a.start().column().get())
                        {
                            up.before_band(end)?;
                        }
                        include(&mut extent, Rect::single(cell));
                    } else {
                        remove = true;
                    }
                },
                "col" if !shift.rows && band.is_none() => {
                    remove = columns::update(
                        &attr,
                        shift,
                        &mut pending,
                        prefix,
                        default_width,
                        &mut records,
                        &mut edits,
                    )?;
                },
                "dimension" => {
                    dimension = Some(attr.span(b"ref")?);
                },
                "mergeCells" | "dataValidations" | "hyperlinks" | "conditionalFormattings"
                    if !empty =>
                {
                    group = Some((start, attr.span(b"count")?, edits.0.len()));
                    kept = 0;
                },
                "protectedRanges" | "ignoredErrors"
                    if !empty
                        && (name == "protectedRanges" || order.is_some() || band.is_some()) =>
                {
                    group = Some((start, start..start, edits.0.len()));
                    kept = 0;
                },
                "protectedRange" | "ignoredError"
                    if name == "protectedRange" || order.is_some() || band.is_some() =>
                {
                    let range = attr.span(b"sqref")?;
                    let input = field(xml, range.clone());
                    if input.is_empty() {
                        return Err(INVALID);
                    }
                    let split;
                    let input = if band.is_some() {
                        split = shift.split(input, false)?;
                        &split
                    } else {
                        input
                    };
                    let (out, _) = shift.ranges(input, RangeKind::Coverage)?;
                    remove = out.is_empty();
                    if !remove {
                        kept += 1;
                        edits.replace(xml, range, out);
                    }
                },
                "mergeCell" => {
                    let r = attr.span(b"ref")?;
                    let rect = Rect::from_a1(field(xml, r.clone())).map_err(|_| INVALID)?;
                    if !shift.intact(rect, "cell shift would split a merged range")? {
                        include(&mut extent, rect);
                        kept += 1;
                    } else if let Some(new) = shift.merge(rect, change, &mut merge_cuts)? {
                        include(&mut extent, new);
                        kept += 1;
                        edits.replace(xml, r, new.a1());
                    } else {
                        remove = true;
                    }
                },
                "rowBreaks" | "colBreaks" => breaks = (name == "rowBreaks") == shift.rows,
                "brk" | "pane" if band.is_none() && (name == "pane" || breaks) => {
                    let pane = name == "pane";
                    let key = if !pane {
                        b"id".as_slice()
                    } else if shift.rows {
                        b"ySplit"
                    } else {
                        b"xSplit"
                    };
                    let span = attr.span(key)?;
                    if !span.is_empty() && (!pane || field(xml, span.clone()) != "0") {
                        if pane && attr.value(b"state")? != "frozen" {
                            return Err("cannot shift split panes");
                        }
                        let n = number(field(xml, span.clone()))?;
                        frozen_at_insert = pane && shift.insert && n + 1 == shift.at;
                        if n >= shift.limit() {
                            return Err(INVALID);
                        }
                        let dest = match order {
                            // Excel keeps at least one line frozen.
                            Some(order) if pane => {
                                let lines = order.boundary(n + 1);
                                frozen_at_cut = lines == 0;
                                Some(lines.saturating_sub(1))
                            },
                            // A manual break stays above the line below it.
                            Some(order) => order.point(n + 1).checked_sub(1),
                            None if shift.insert && !pane => {
                                shift.point(n + 1).and_then(|d| d.checked_sub(1))
                            },
                            None => shift.point(n),
                        }
                        .filter(|&d| d < shift.limit())
                        .ok_or("shift crosses a page break or frozen pane boundary")?;
                        if n != dest {
                            edits.number(span, dest);
                        }
                    }
                },
                "filterColumn" if !shift.rows && band.is_none() => {
                    return Err("cannot shift filter column indexes");
                },
                "legacyDrawing" if objects || order.is_some() => {},
                "tableParts" | "legacyDrawing" if band.is_none() => {
                    return Err("unsupported drawing or table");
                },
                _ => {},
            }
            if empty
                && let Some(order) = order
                && name == if shift.rows { "row" } else { "c" }
            {
                records.end(order, xml, end, &mut edits)?;
            }
            if (band.is_none() || matches!(name, "autoFilter" | "sortState" | "sortCondition"))
                && !remove
                && !matches!(
                    name,
                    "dimension"
                        | "mergeCell"
                        | "row"
                        | "col"
                        | "c"
                        | "v"
                        | "t"
                        | "hyperlink"
                        | "protectedRange"
                )
                && !(order.is_some() && name == "ignoredError")
            {
                let selection = matches!(name, "selection" | "pane" | "sheetView");

                for key in [
                    b"ref".as_slice(),
                    b"sqref",
                    b"activeCell",
                    b"topLeftCell",
                    b"syncRef",
                ] {
                    let range = attr.span(key)?;
                    if range.is_empty() || selection && order.is_some() && key != b"topLeftCell" {
                        continue;
                    }
                    if name == "pane" && frozen_at_cut {
                        continue;
                    }
                    let input = field(xml, range.clone());
                    if key == b"topLeftCell" && shift.insert {
                        if name == "pane" && frozen_at_insert {
                            continue;
                        }
                        if name == "sheetView" {
                            let cell = Cell::from_a1(input).map_err(|_| INVALID)?;
                            let top = if shift.rows {
                                cell.row().get()
                            } else {
                                cell.column().get()
                            };
                            if top == shift.at {
                                continue;
                            }
                        }
                    }
                    if let Some(cut) = band {
                        let area = Rect::from_a1(input).map_err(|_| INVALID)?;
                        // Straddling the data rows leaves the rectangle in place.
                        // A partial shift through the header would split it.
                        let crosses_header =
                            name == "autoFilter" && cut.start().row() <= area.start().row();
                        match shift.intact(area, "cell shift crosses part of a filter header") {
                            Ok(true) => {},
                            Err(reason) if crosses_header => return Err(reason),
                            _ => continue,
                        }
                        if name == "autoFilter" {
                            if cut.contains(area.start())
                                && cut.end().0 >= area.end().0
                                && cut.end().1 >= area.end().1
                            {
                                remove = true;
                                break;
                            }
                            if !shift.rows
                                && shift.at + shift.count > area.start().column().get()
                                && !empty
                            {
                                return Err("cannot shift filter column indexes");
                            }
                        }
                    }
                    if name == "autoFilter" && shift.rows && !shift.insert && key == b"ref" {
                        let (header, ..) =
                            litchi_sheet::formula::text::parse_range(input).ok_or(INVALID)?;
                        if shift.point(header).is_none() {
                            return Err("cannot delete the header row of an auto filter");
                        }
                    }
                    let kind = if selection {
                        RangeKind::Selection
                    } else {
                        RangeKind::Cells
                    };
                    let (out, _) = shift.ranges(input, kind)?;
                    if out.is_empty() {
                        return Err(if name.starts_with("sort") {
                            "the deleted range holds the key of the stored sort order; \
                             set sort=none on the worksheet first"
                        } else {
                            "deleted range owns worksheet metadata"
                        });
                    }
                    edits.replace(xml, range, out);
                }
            }
        }
        if remove {
            if empty {
                edits.remove(start..end);
            } else {
                drop_at = Some((depth, start));
            }
        }
        depth += usize::from(!empty);
        if depth > crate::raw::worksheet::MAX_XML_DEPTH {
            return Err(INVALID);
        }
    }
    if let Some(Change::DeleteBand { positions, .. }) = change {
        // A record strictly beyond every cut except possibly the last
        // proves that every individual command would change the sheet.
        for (i, &pos) in positions.iter().enumerate() {
            if last_in_band.is_none_or(|n| n < pos + i as u32 + u32::from(i + 1 < positions.len()))
            {
                return Err("cannot confirm that every cell shift changes the sheet");
            }
        }
    }
    if change.is_some() && !data {
        return Err(INVALID);
    }
    // At equal offsets a moved cell must precede removal of the old
    // occupant. splice sorts by start, retaining this order for ties.
    up.place(prefix, &mut edits);
    if edits.0.is_empty() {
        return Ok(edits);
    }
    for span in spans {
        edits.remove(span);
    }
    if let Some(r) = dimension
        && !r.is_empty()
    {
        let new = extent.map_or_else(|| "A1".to_owned(), |a| a.a1());
        edits.replace(xml, r, new);
    }
    Ok(edits)
}
