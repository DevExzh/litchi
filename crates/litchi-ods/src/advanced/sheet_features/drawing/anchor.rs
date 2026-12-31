//! Insert drawings into logical cells, rewriting each physical run once.
use super::super::{
    Group, MAX_COLUMNS, MAX_ROWS, RowRun, Span, Splice, after_rows, cell_runs, invalid, row_markup,
    row_runs, run_markup, runs,
};
use crate::worksheet::validation::MAX_CONTENT_XML_BYTES;
use litchi_core::Result;

fn containing(runs: &[RowRun], n: u32) -> Option<&RowRun> {
    runs.get(runs.partition_point(|r| r.first <= n).checked_sub(1)?)
        .filter(|r| n - r.first < r.repeat)
}

// Repetition applies to cell data. Drawings and annotations live only
// at the first logical occurrence, including when both axes repeat.
pub(in crate::advanced::sheet_features) fn objects(
    spans: &[Span],
    run: usize,
) -> impl Iterator<Item = &Span> {
    let mut end = 0;
    super::descendants(spans, run).filter_map(move |(_, s)| {
        if s.start < end
            || !(s.namespace.as_deref() == Some(super::DRAW)
                || super::is_element(s, super::OFFICE, "annotation")
                || super::is_element(s, super::OFFICE, "annotation-end"))
        {
            return None;
        }
        end = s.end;
        Some(s)
    })
}

// Changes are ordered by logical coordinate, then source offset. Collapse
// the cells of each row first, then the rows of each sheet. A physical run
// contributes either disjoint edits or one replacement of the entire run.
fn combine(
    xml: &str,
    spans: &[Span],
    runs: &[RowRun],
    first_row: bool,
    mut changes: &mut [(u32, Splice)],
    remaining: &mut usize,
    emit: &mut dyn FnMut(Splice),
) -> Result<()> {
    while let Some((n, _)) = changes.first() {
        let Some(run) = containing(runs, *n) else {
            return invalid("missing ODS drawing anchor");
        };
        let end = changes.partition_point(|(i, _)| i - run.first < run.repeat);
        let (group, rest) = changes.split_at_mut(end);
        if run.repeat == 1 {
            for (_, change) in group {
                emit(std::mem::take(change));
            }
        } else {
            let change = within(xml, spans, run, first_row, group)?;
            *remaining = remaining
                .checked_sub(change.1.len())
                .ok_or_else(expansion_limit)?;
            emit(change);
        }
        changes = rest;
    }
    Ok(())
}

fn expansion_limit() -> litchi_core::Error {
    super::invalid_error("ODS drawing expansion exceeds the content limit")
}

pub(in crate::advanced::sheet_features) fn within(
    xml: &str,
    spans: &[Span],
    run: &RowRun,
    first_row: bool,
    changes: &[(u32, Splice)],
) -> Result<Splice> {
    let span = &spans[run.span];
    let repeat = if span.local == "table-row" {
        "table:number-rows-repeated"
    } else {
        "table:number-columns-repeated"
    };
    let tag = &xml[span.start..span.tag_end];
    let body = &xml[span.tag_end..span.end];
    let mut plain = String::new();
    let mut cursor = span.start;
    let mut removed = Vec::new();
    for s in objects(spans, run.span) {
        plain.push_str(&xml[cursor..s.start]);
        removed.push((s.end, s.end - span.start - plain.len()));
        cursor = s.end;
    }
    if !removed.is_empty() {
        plain.push_str(&xml[cursor..span.end]);
    }
    let mut parts = Vec::new();
    let mut next = run.first;
    let mut left = MAX_CONTENT_XML_BYTES;
    // Only the first logical copy owns drawings and annotations. In other
    // copies translate both ends of a nested replacement past removed objects.
    for edits in changes.chunk_by(|a, b| a.0 == b.0) {
        let at = edits[0].0;
        if !removed.is_empty() && next < at {
            if first_row && next == run.first {
                parts.push(Group {
                    first: next,
                    length: 1,
                    tag: tag.to_owned(),
                    body: body.to_owned(),
                });
                next += 1;
            }
            if next < at {
                parts.push(Group {
                    first: next,
                    length: at - next,
                    tag: tag.to_owned(),
                    body: plain[tag.len()..].to_owned(),
                });
            }
        }
        let original = removed.is_empty() || (at == run.first && first_row);
        let source = if original {
            &xml[span.start..span.end]
        } else {
            &plain
        };
        let offset = |pos: usize| {
            let skip = if original {
                0
            } else {
                removed.partition_point(|(end, _)| *end <= pos)
            };
            pos - span.start - if skip == 0 { 0 } else { removed[skip - 1].1 }
        };
        let mut raw = String::new();
        let mut cursor = 0;
        let mut split = tag.len() - usize::from(tag.ends_with("/>"));
        for (_, (range, bytes)) in edits {
            if range.start == span.start && range.end == span.tag_end && !body.is_empty() {
                split = bytes.len();
            }
            raw.push_str(&source[cursor..offset(range.start)]);
            raw.push_str(&String::from_utf8_lossy(bytes));
            cursor = offset(range.end);
        }
        raw.push_str(&source[cursor..]);
        left = left.checked_sub(raw.len()).ok_or_else(expansion_limit)?;
        let rest = raw.split_off(split);
        parts.push(Group {
            first: at,
            length: 1,
            tag: raw,
            body: rest,
        });
        next = at + 1;
    }
    if !removed.is_empty() && next - run.first < run.repeat {
        parts.push(Group {
            first: next,
            length: run.repeat - (next - run.first),
            tag: tag.to_owned(),
            body: plain[tag.len()..].to_owned(),
        });
    }
    let markup = run_markup(xml, spans, run, repeat, &parts)?;
    Ok((span.start..span.end, runs::split_markup(markup)?))
}

pub(in crate::advanced::sheet_features) fn insert(
    xml: &str,
    spans: &[Span],
    table: usize,
    (row, col): (u32, u32),
    element: String,
    moving: Option<usize>,
) -> Result<Splice> {
    let mut edits = Vec::new();
    insert_cells(
        xml,
        spans,
        table,
        &mut [Insertion {
            row,
            column: col,
            element,
            index: 0,
            previous_rows: 0,
        }],
        moving,
        String::new(),
        &mut edits,
    )?;
    edits
        .pop()
        .ok_or_else(|| super::invalid_error("missing picture insertion"))
}

pub(super) struct Insertion {
    pub row: u32,
    pub column: u32,
    pub element: String,
    pub index: usize,
    pub previous_rows: u32,
}

// Grouping by logical cell lets a shared anchor take one insertion. For
// new rows and columns, emit padding only between successive destinations.
pub(super) fn insert_cells(
    xml: &str,
    spans: &[Span],
    table: usize,
    cells: &mut [Insertion],
    moving: Option<usize>,
    mut appended: String,
    edits: &mut Vec<Splice>,
) -> Result<()> {
    if cells.is_empty() && appended.is_empty() {
        return Ok(());
    }
    let rows = row_runs(xml, spans, table)?;
    let end = |runs: &[RowRun]| runs.last().map_or(0, |r| r.first.saturating_add(r.repeat));
    let mut next_row = end(&rows);
    let bind = |markup| super::bind(markup, xml, "table", super::TABLE);
    let mut cell_budget = MAX_CONTENT_XML_BYTES;
    let mut row_edits = Vec::new();
    let mut cell_edits = Vec::new();
    let mut columns = Vec::new();
    let mut owner = None;
    for group in cells.chunk_by_mut(|a, b| a.row == b.row) {
        let row = group[0].row;
        let r = containing(&rows, row);
        if owner != r.map(|r| r.span) {
            owner = r.map(|r| r.span);
            columns = owner
                .map(|i| cell_runs(xml, spans, i))
                .transpose()?
                .unwrap_or_default();
        }
        cell_edits.clear();
        let mut next = end(&columns);
        let mut tail = String::new();
        // A row padded by an earlier addition starts with one blank cell.
        // Appending a one-column gap writes an explicit repeat of one;
        // splitting a larger gap leaves the repeat implicit.
        let mut wire: Vec<_> = group.iter().collect();
        litchi_core::private::sort_by_key(&mut wire, |c| c.index);
        if r.is_none() && wire[0].previous_rows > row {
            if group[0].column != 0 {
                tail.push_str("<table:table-cell/>");
            }
            next = 1;
        }
        let mut ones = Vec::new();
        let mut width = next;
        for cell in wire {
            let col = cell.column;
            if row >= MAX_ROWS || col >= MAX_COLUMNS {
                return invalid("the anchor is outside the worksheet");
            }
            if col.checked_sub(width) == Some(1) {
                ones.push(width);
            }
            width = width.max(col + 1);
        }
        for Insertion {
            column: col,
            element,
            ..
        } in group
        {
            let c = containing(&columns, *col);
            if let Some(frame) = moving {
                let owner = c.or(r).map_or(table, |run| run.span);
                if !same_bindings((xml, spans), frame, (xml, spans), owner) {
                    return Err(litchi_core::Error::Unsupported(
                        "moving the drawing would change or lose an XML namespace binding".into(),
                    ));
                }
            }
            if let Some(c) = c {
                let cell = &spans[c.span];
                if cell.local != "table-cell" {
                    return Err(litchi_core::Error::Unsupported(
                        "the anchor is a covered cell".into(),
                    ));
                }
                let change = super::insert(xml, cell, cell.close_start, std::mem::take(element))?;
                cell_edits.push((*col, change));
            } else {
                if *col > next {
                    if *col - next == 1 && ones.binary_search(&next).is_err() {
                        tail.push_str(&bind("<table:table-cell/>".to_owned()));
                    } else {
                        tail.push_str(&bind(format!(
                            r#"<table:table-cell table:number-columns-repeated="{}"/>"#,
                            *col - next
                        )));
                    }
                }
                let repeat = if ones.binary_search(col).is_ok() {
                    r#" table:number-columns-repeated="1""#
                } else {
                    ""
                };
                let cell = format!("<table:table-cell{repeat}>{element}</table:table-cell>");
                if r.is_none() && next == 0 {
                    tail.push_str(&cell);
                } else {
                    tail.push_str(&bind(cell));
                }
                next = *col + 1;
            }
        }
        if let Some(r) = r {
            combine(
                xml,
                spans,
                &columns,
                row == r.first,
                &mut cell_edits,
                &mut cell_budget,
                &mut |change| row_edits.push((row, change)),
            )?;
            if !tail.is_empty() {
                let s = &spans[r.span];
                let at = columns.last().map_or(s.close_start, |c| spans[c.span].end);
                let change = super::insert(xml, s, at, tail)?;
                row_edits.push((row, change));
            }
        } else {
            if row > next_row {
                appended.push_str(&bind(row_markup(row - next_row, &[], "", None)));
            }
            appended.push_str(&bind(format!("<table:table-row>{tail}</table:table-row>")));
            next_row = row + 1;
        }
    }
    let mut row_budget = MAX_CONTENT_XML_BYTES;
    combine(
        xml,
        spans,
        &rows,
        true,
        &mut row_edits,
        &mut row_budget,
        &mut |change| edits.push(change),
    )?;
    if !appended.is_empty() {
        edits.push(super::insert(
            xml,
            &spans[table],
            after_rows(spans, table),
            appended,
        )?);
    }
    Ok(())
}

/// A frame moves with its bytes and style references. A group cannot move
/// just one of its children to another cell.
pub(crate) fn relocate(
    source: &[u8],
    sheet: &str,
    kind: super::DrawingKind,
    index: usize,
    cell: (u32, u32),
    limit: usize,
) -> Result<Vec<u8>> {
    use super::super::{
        TABLE, content, drawing_spans, invalid_error, is_element, select_sheet, splice_sheet,
    };
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    let frames = drawing_spans(&xml, &spans, sheet, kind)?;
    let loc = frames
        .get(index)
        .ok_or_else(|| invalid_error("ODS drawing is missing"))?;
    if loc.role == super::Role::Preview {
        return Err(litchi_core::Error::Unsupported(super::PREVIEW.into()));
    }
    let span = &spans[loc.span];
    if !span
        .parent
        .is_some_and(|i| is_element(&spans[i], TABLE, "table-cell"))
    {
        return Err(litchi_core::Error::Unsupported(
            "cannot detach a grouped picture".into(),
        ));
    }
    let markup = xml[span.start..span.end].to_owned();
    let insertion = insert(&xml, &spans, table, cell, markup.clone(), Some(loc.span))?;
    if insertion.0.contains(&span.start) {
        // Both changes occupy a single repeated cell or row. Split its
        // content after detaching the frame, then publish one replacement.
        let mut detached = xml.clone();
        detached.replace_range(span.start..span.end, "");
        let detached_spans = super::scan(&detached)?;
        let mut moved = insert(&detached, &detached_spans, table, cell, markup, None)?;
        moved.0.end += span.end - span.start;
        return splice_sheet(source, vec![moved], limit);
    }
    splice_sheet(
        source,
        vec![(span.start..span.end, Vec::new()), insertion],
        limit,
    )
}

// Compare the expanded names that would be written. Local declarations
// on the fragment move with it, including declarations on nested elements.
fn same_bindings(
    (xml, spans): (&str, &[Span]),
    frame: usize,
    next: (&str, &[Span]),
    destination: usize,
) -> bool {
    use quick_xml::{
        Reader,
        events::Event,
        name::{NamespaceResolver, QName, ResolveResult},
    };
    let scope = |xml: &str, spans: &[Span], parent: Option<usize>| {
        let mut scope = NamespaceResolver::default();
        let chain: Vec<usize> = std::iter::successors(parent, |&i| spans[i].parent).collect();
        for i in chain.into_iter().rev() {
            let s = &spans[i];
            let raw = &xml[s.start..s.tag_end];
            if raw.contains("xmlns") {
                let (Event::Start(tag) | Event::Empty(tag)) =
                    Reader::from_str(raw).read_event().ok()?
                else {
                    return None;
                };
                scope.push(&tag).ok()?;
            }
        }
        Some(scope)
    };
    let span = &spans[frame];
    let (Some(mut old), Some(mut new)) = (
        scope(xml, spans, span.parent),
        scope(next.0, next.1, Some(destination)),
    ) else {
        return false;
    };
    let mut reader = Reader::from_str(&xml[span.start..span.end]);
    loop {
        let Ok(event) = reader.read_event() else {
            return false;
        };
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                if old.push(&tag).is_err() || new.push(&tag).is_err() {
                    return false;
                }
                let same = |name: QName<'_>, element| {
                    let uri = old.resolve(name, element).0;
                    !matches!(uri, ResolveResult::Unknown(_)) && uri == new.resolve(name, element).0
                };
                if !same(tag.name(), true)
                    || !tag.attributes().with_checks(false).all(|a| {
                        a.is_ok_and(|a| {
                            crate::advanced::is_namespace_declaration(a.key.as_ref())
                                || same(a.key, false)
                        })
                    })
                {
                    return false;
                }
                if !empty {
                    continue;
                }
            },
            Event::End(_) => {},
            Event::Eof => return true,
            _ => continue,
        }
        old.pop();
        new.pop();
    }
}

/// Direct pictures stay at the same address when their anchor line
/// disappears. Reinsert the original frames before unused images are
/// pruned, after all reference changes have been applied to the grid.
#[inline(never)]
pub(in crate::advanced::sheet_features) fn reanchor(
    old: (&str, &[Span], usize),
    sheet: &str,
    rows: bool,
    at: u32,
    bytes: Vec<u8>,
    limit: usize,
) -> Result<Vec<u8>> {
    let (xml, spans, table) = old;
    if !xml[spans[table].start..spans[table].end].contains("<draw:frame") {
        return Ok(bytes);
    }
    let mut frames = Vec::new();
    for row in row_runs(xml, spans, table)? {
        if rows && row.first != at {
            continue;
        }
        let r = &spans[row.span];
        if !xml[r.start..r.end].contains("<draw:frame") {
            continue;
        }
        for cell in cell_runs(xml, spans, row.span)? {
            if !rows && cell.first != at {
                continue;
            }
            for (i, frame) in super::descendants(spans, cell.span) {
                if frame.parent == Some(cell.span)
                    && super::is_element(frame, super::DRAW, "frame")
                    && super::picture_frame(spans, i)
                {
                    frames.push((row.first, cell.first, i));
                }
            }
        }
    }
    if frames.is_empty() {
        return Ok(bytes);
    }
    let (after, owners) = super::content(&bytes)?;
    let table = super::super::select_sheet(&after, &owners, sheet)?;
    let lines = row_runs(&after, &owners, table)?;
    let mut cells = Vec::new();
    let mut previous = None;
    let mut columns = Vec::new();
    for group in frames.chunk_by(|a, b| (a.0, a.1) == (b.0, b.1)) {
        let (row, column, index) = group[0];
        let mut element = String::new();
        let mut owner = table;
        if let Some(line) = containing(&lines, row) {
            owner = line.span;
            if previous != Some(owner) {
                columns = cell_runs(&after, &owners, line.span)?;
                previous = Some(owner);
            }
            if let Some(cell) = containing(&columns, column) {
                owner = cell.span;
            }
        }
        for &(_, _, i) in group {
            if !same_bindings((xml, spans), i, (&after, &owners), owner) {
                return invalid(
                    "the next cell changes picture namespace bindings. Move the picture before removing the line",
                );
            }
            element.push_str(&xml[spans[i].start..spans[i].end]);
        }
        cells.push(Insertion {
            row,
            column,
            index,
            element,
            previous_rows: 0,
        });
    }
    let mut edits = Vec::new();
    insert_cells(
        &after,
        &owners,
        table,
        &mut cells,
        None,
        String::new(),
        &mut edits,
    )?;
    super::splice_sheet(&bytes, edits, limit)
}
