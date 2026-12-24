//! Namespace-aware source spans for the grid and its reference carriers.

use super::body::{self, Edits, Up};
use super::{Change, GridResult, INVALID, Shift, guard};
use crate::raw::namespace::is_spreadsheetml_name;
use litchi_core::xml::escape_xml;
use litchi_sheet::{Cell, Rect};
use quick_xml::{NsReader, events::Event};

#[inline(never)]
fn attribute(
    bytes: &[u8],
    start: usize,
    tag: &quick_xml::events::BytesStart<'_>,
    key: &[u8],
) -> GridResult<std::ops::Range<usize>> {
    guard::attribute(bytes, start, tag, key).map_err(|_| INVALID)
}

pub(super) fn rewrite(
    bytes: &[u8],
    shift: Shift,
    change: Option<Change<'_>>,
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
    shift: Shift,
    change: Option<Change<'_>>,
    sheet: &str,
    index: usize,
    workbook: bool,
) -> GridResult<Edits> {
    let xml = std::str::from_utf8(bytes).map_err(|_| INVALID)?;
    let mut reader = NsReader::from_reader(bytes);
    let mut edits = Edits::default();
    let mut depth = 0usize;
    let mut prefix = String::new();
    let mut pending = change.filter(|_| shift.insert);
    let mut extent: Option<Rect> = None;
    let mut include = |rect: Rect| extent = Some(extent.map_or(rect, |a| a.union(rect)));
    if let Some(Change::Rows(at, lines)) = change {
        for (i, line) in lines.iter().enumerate().filter(|(_, l)| l.cells > 0) {
            let r = at + i as u32;
            include(
                Rect::new(Cell::at(r, 0).map_err(|_| INVALID)?, r + 1, line.cells)
                    .map_err(|_| INVALID)?,
            );
        }
    }
    let mut dimension = None;
    let mut merges: Option<(usize, std::ops::Range<usize>, usize)> = None;
    let mut kept = 0;
    let mut row = None;
    let mut column = None;
    let mut breaks = false;
    let mut data = false;
    let mut drop_at = None;
    let mut moving = None;
    let mut up = Up::default();
    let band = match change {
        Some(Change::Cells { area, .. }) => Some(area),
        _ => None,
    };
    loop {
        let start = bytes.len() - reader.get_ref().len();
        let (ns, event) = reader.read_resolved_event().map_err(|_| INVALID)?;
        let empty = matches!(event, Event::Empty(_));
        let tag = match event {
            Event::Start(tag) | Event::Empty(tag) => {
                if !is_spreadsheetml_name(&ns, tag.name(), tag.local_name().as_ref()) {
                    return Err("extension or alternate markup may contain grid references");
                }
                tag
            },
            Event::End(tag) => {
                depth = depth.checked_sub(1).ok_or(INVALID)?;
                let end = bytes.len() - reader.get_ref().len();
                match tag.local_name().as_ref() {
                    b"mergeCells" if change.is_some() && band.is_none() => {
                        let (begin, count, checkpoint) = merges.take().ok_or(INVALID)?;
                        if kept == 0 {
                            edits.0.truncate(checkpoint);
                            edits.push((begin..end, String::new()));
                        } else if !count.is_empty() && xml[count.clone()] != kept.to_string() {
                            edits.push((count, kept.to_string()));
                        }
                    },
                    b"sheetData" if shift.rows => {
                        if let Some(lines) = pending.take() {
                            edits.push((start..start, body::inserted(lines, &prefix)));
                        }
                    },
                    b"cols" if !shift.rows => {
                        if let Some(lines) = pending.take() {
                            edits.push((start..start, body::inserted(lines, &prefix)));
                        }
                    },
                    b"c" => {
                        if let Some((begin, address, dest)) = moving.take() {
                            up.take(xml, begin..end, address, dest);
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
                    edits.push((begin..end, String::new()));
                    drop_at = None;
                }
                continue;
            },
            Event::Eof if depth == 0 && pending.is_none() => break,
            Event::Eof | Event::DocType(_) => return Err(INVALID),
            _ => continue,
        };
        let end = bytes.len() - reader.get_ref().len();
        let local = tag.local_name();
        let name = local.as_ref();
        guard::direct(&tag).map_err(|_| INVALID)?;
        let attr = |key: &[u8]| attribute(bytes, start, &tag, key);
        let value = |key: &[u8]| -> GridResult<&str> { Ok(&xml[attr(key)?]) };
        if depth == 0 {
            if name
                != if workbook {
                    b"workbook".as_slice()
                } else {
                    b"worksheet"
                }
            {
                return Err(INVALID);
            }
            prefix = tag.name().prefix().map_or_else(String::new, |p| {
                format!("{}:", String::from_utf8_lossy(p.as_ref()))
            });
        }
        if name == b"calcPr" && value(b"refMode")? == "R1C1" {
            return Err("cannot shift R1C1 formulas");
        }
        if name == b"extLst" {
            return Err("worksheet or workbook extension list may contain grid references");
        }
        if name == b"row"
            && band.is_some()
            && shift.rows
            && tag.attributes_raw().windows(5).any(|w| w == b"xmlns")
        {
            return Err("cannot move cells between row-local XML namespaces");
        }
        if name == b"f" && !matches!(value(b"t")?, "" | "normal") {
            return Err("cannot shift shared, array or data-table formulas");
        }
        let selected = change.is_some();
        let mut remove = false;
        if matches!(
            name,
            b"f" | b"formula" | b"formula1" | b"formula2" | b"definedName"
        ) && !empty
            && band.is_none()
        {
            let local = if workbook {
                value(b"localSheetId")?
                    .parse::<usize>()
                    .ok()
                    .map(|i| i == index)
            } else {
                Some(selected)
            };
            let span = reader.read_to_end(tag.name()).map_err(|_| INVALID)?;
            let range = end..end
                .checked_add((span.end - span.start) as usize)
                .ok_or(INVALID)?;
            let raw = xml.get(range.clone()).ok_or(INVALID)?;
            if raw.contains('<') {
                return Err("formula contains nested XML markup");
            }
            let input = quick_xml::escape::unescape(raw).map_err(|_| INVALID)?;
            if drop_at.is_none()
                && let Some(output) = shift.formula(&input, sheet, local)?
            {
                edits.push((range, escape_xml(&output)));
            }
            continue;
        }
        if name == b"hyperlink" && band.is_none() {
            let loc = attr(b"location")?;
            if !loc.is_empty() {
                let input = quick_xml::escape::unescape(&xml[loc.clone()]).map_err(|_| INVALID)?;
                if let Some(output) = shift.formula(&input, sheet, Some(selected))? {
                    edits.push((loc, escape_xml(&output)));
                }
            }
        }
        if selected && drop_at.is_none() {
            match name {
                b"sheetProtection" if !matches!(value(b"sheet")?, "0" | "false") => {
                    return Err("worksheet protection prevents shifting cells");
                },
                b"sheetData" => {
                    if std::mem::replace(&mut data, true) || depth != 1 {
                        return Err(INVALID);
                    }
                    if let Some(change) = pending
                        && (!shift.rows || empty)
                    {
                        let body = body::inserted(change, &prefix);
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
                b"row" => {
                    let r = attr(b"r")?;
                    let n = number(&xml[r.clone()])?;
                    if !data
                        || depth != 2
                        || n >= litchi_sheet::ROWS
                        || row.is_some_and(|prev| prev >= n)
                    {
                        return Err(INVALID);
                    }
                    row = Some(n);
                    column = None;
                    if band.is_some() && shift.rows {
                        up.row(n, start, end, empty);
                    } else if shift.rows {
                        if n >= shift.at
                            && let Some(lines) = pending.take()
                        {
                            edits.push((start..start, body::inserted(lines, &prefix)));
                        }
                        match shift.point(n) {
                            None => remove = true,
                            Some(dest) if dest >= shift.limit() => return Err(INVALID),
                            Some(dest) if n != dest => edits.push((r, (dest + 1).to_string())),
                            _ => {},
                        }
                    }
                },
                b"c" => {
                    let r = attr(b"r")?;
                    let mut cell = Cell::from_a1(&xml[r.clone()]).map_err(|_| INVALID)?;
                    let (i, j) = (cell.row().get(), cell.column().get());
                    if depth != 3 || row != Some(i) || column.is_some_and(|prev| prev >= j) {
                        return Err(INVALID);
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
                    let dest = if affected { shift.point(n) } else { Some(n) };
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
                                    up.take(xml, start..end, r, cell);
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
                        include(Rect::single(cell));
                    } else {
                        remove = true;
                    }
                },
                b"col" if !shift.rows && band.is_none() => {
                    let (lo, hi) = (attr(b"min")?, attr(b"max")?);
                    let (a, b) = (number(&xml[lo.clone()])?, number(&xml[hi.clone()])?);
                    if a > b || b >= shift.limit() {
                        return Err(INVALID);
                    }
                    if shift.insert && a < shift.at && b >= shift.at {
                        return Err("column insertion would split a styled column interval");
                    }
                    if a >= shift.at
                        && let Some(line) = pending.take()
                    {
                        edits.push((start..start, body::inserted(line, &prefix)));
                    }
                    if let Some((first, last)) = shift.interval(a, b) {
                        if last >= shift.limit() {
                            return Err(INVALID);
                        }
                        if a != first {
                            edits.push((lo, (first + 1).to_string()));
                        }
                        if b != last {
                            edits.push((hi, (last + 1).to_string()));
                        }
                    } else {
                        remove = true;
                    }
                },
                b"dimension" => {
                    dimension = Some(attr(b"ref")?);
                },
                b"mergeCells" if !empty && band.is_none() => {
                    merges = Some((start, attr(b"count")?, edits.0.len()));
                    kept = 0;
                },
                b"mergeCell" if band.is_none() => {
                    let r = attr(b"ref")?;
                    let rect = Rect::from_a1(&xml[r.clone()]).map_err(|_| INVALID)?;
                    let origin = rect.start();
                    remove = shift
                        .point(if shift.rows {
                            origin.row().get()
                        } else {
                            origin.column().get()
                        })
                        .is_none();
                    if !remove {
                        let out = shift.ranges(&xml[r.clone()], false)?;
                        let new = Rect::from_a1(out.as_deref().unwrap_or(&xml[r.clone()]))
                            .map_err(|_| INVALID)?;
                        if new.rows() == 1 && new.columns() == 1 {
                            remove = true;
                        } else {
                            include(new);
                            kept += 1;
                            if let Some(value) = out {
                                edits.push((r, value));
                            }
                        }
                    }
                },
                b"rowBreaks" | b"colBreaks" => breaks = (name == b"rowBreaks") == shift.rows,
                b"brk" if breaks && band.is_none() => {
                    let id = attr(b"id")?;
                    let n = number(&xml[id.clone()])?;
                    if n >= shift.limit() {
                        return Err(INVALID);
                    }
                    let dest = shift
                        .point(n)
                        .filter(|&d| d < shift.limit())
                        .ok_or("cannot delete a page break")?;
                    if dest != n {
                        edits.push((id, (dest + 1).to_string()));
                    }
                },
                b"pane" if band.is_none() => {
                    let split = attr(if shift.rows { b"ySplit" } else { b"xSplit" })?;
                    if !split.is_empty() {
                        if value(b"state")? != "frozen" {
                            return Err("cannot shift split panes");
                        }
                        let n = xml[split.clone()].parse::<u32>().map_err(|_| INVALID)?;
                        if n >= shift.limit() {
                            return Err(INVALID);
                        }
                        if n > shift.at {
                            let end = shift.point(n - 1).ok_or("deletion overlaps frozen panes")?;
                            edits.push((split, (end + 1).to_string()));
                        }
                    }
                },
                b"filterColumn" if !shift.rows && band.is_none() => {
                    return Err("cannot shift filter column indexes");
                },
                b"cfvo" if value(b"type")? == "formula" => {
                    return Err("cannot shift conditional formatting thresholds");
                },
                b"scenarios" | b"dataConsolidate" | b"customSheetViews" | b"controls"
                | b"oleObjects" | b"tableParts" | b"drawing" | b"legacyDrawing" => {
                    return Err("worksheet has additional grid dependencies");
                },
                _ => {},
            }
            for key in [b"ref".as_slice(), b"sqref", b"activeCell", b"topLeftCell"] {
                let range = attr(key)?;
                if range.is_empty()
                    || name == b"dimension"
                    || (name == b"mergeCell" && band.is_none())
                {
                    continue;
                }
                let selection = matches!(name, b"selection" | b"pane" | b"sheetView");
                if let Some(area) = band {
                    // Cell shifts never rewrite formulas or range metadata.
                    // A merged cell in the moving band cannot be split.
                    if name == b"mergeCell" {
                        let merge = Rect::from_a1(&xml[range]).map_err(|_| INVALID)?;
                        let (r, c) = merge.end();
                        if r > area.start().row().get()
                            && c > area.start().column().get()
                            && if shift.rows {
                                merge.start().column().get() < area.end().1
                            } else {
                                merge.start().row().get() < area.end().0
                            }
                        {
                            return Err("cell shift intersects a merged range");
                        }
                        include(merge);
                    }
                } else if !remove && let Some(out) = shift.ranges(&xml[range.clone()], selection)? {
                    edits.push((range, out));
                }
            }
        }
        if remove {
            if empty {
                edits.push((start..end, String::new()));
            } else {
                drop_at = Some((depth, start));
            }
        }
        depth += usize::from(!empty);
        if depth > crate::raw::worksheet::MAX_XML_DEPTH {
            return Err(INVALID);
        }
    }
    if change.is_some() && !data {
        return Err(INVALID);
    }
    // At equal offsets a moved cell must precede removal of the old
    // occupant. splice sorts by start, retaining this order for ties.
    let removals = edits.0.len();
    up.place(&prefix, &mut edits)?;
    if edits.0.len() != removals {
        edits.0.rotate_left(removals);
    }
    if edits.0.is_empty() {
        return Ok(edits);
    }
    if let Some(r) = dimension
        && !r.is_empty()
    {
        let new = extent.map_or_else(|| "A1".to_owned(), |a| a.a1());
        if xml[r.clone()] != new {
            edits.push((r, new));
        }
    }
    Ok(edits)
}
