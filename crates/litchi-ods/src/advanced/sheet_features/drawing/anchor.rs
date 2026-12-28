//! Insert a drawing in one logical cell. Split only its containing runs.
use super::super::{
    Group, MAX_COLUMNS, MAX_ROWS, RowRun, Span, Splice, after_rows, cell_runs, invalid, row_markup,
    row_runs, run_markup, runs,
};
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

pub(in crate::advanced::sheet_features) fn within(
    xml: &str,
    spans: &[Span],
    run: &RowRun,
    n: u32,
    first_row: bool,
    change: Splice,
) -> Result<Splice> {
    if run.repeat == 1 {
        return Ok(change);
    }
    let span = &spans[run.span];
    let repeat = if span.local == "table-row" {
        "table:number-rows-repeated"
    } else {
        "table:number-columns-repeated"
    };
    let tag = &xml[span.start..span.tag_end];
    let body = &xml[span.tag_end..span.end];
    let mut plain = String::new();
    let mut cursor = span.tag_end;
    let (range, bytes) = change;
    let mut shifted = range.start - span.start;
    let mut replaced = 0;
    for s in objects(spans, run.span) {
        plain.push_str(&xml[cursor..s.start]);
        if s.end <= range.start {
            shifted -= s.end - s.start;
        } else if s.end <= range.end {
            replaced += s.end - s.start;
        }
        cursor = s.end;
    }
    plain.push_str(&xml[cursor..span.end]);
    let mut parts = Vec::new();
    let mut add = |first, length, raw: &str, text: &str| {
        if length > 0 {
            parts.push(Group {
                first,
                length,
                tag: raw.to_owned(),
                body: text.to_owned(),
            });
        }
    };
    let first = run.first;
    if n > first && first_row && plain.len() != body.len() {
        add(first, 1, tag, body);
        add(first + 1, n - first - 1, tag, &plain);
    } else {
        add(first, n - first, tag, &plain);
    }
    let mut raw = if range.start == span.start {
        String::from_utf8_lossy(&bytes).into_owned()
    } else if n == first && first_row {
        [
            &xml[span.start..range.start],
            &String::from_utf8_lossy(&bytes),
            &xml[range.end..span.end],
        ]
        .concat()
    } else {
        // A nested cell replacement may itself cover objects removed
        // from the plain row. Its trailing bytes are still unchanged.
        let mut raw = tag.to_owned() + &plain;
        raw.replace_range(
            shifted..shifted + range.len() - replaced,
            &String::from_utf8_lossy(&bytes),
        );
        raw
    };
    let split = tag.len() - usize::from(tag.ends_with("/>"));
    let rest = if range.start == span.start && range.end == span.tag_end && !body.is_empty() {
        // A row layout edit replaces just the opening tag.
        if n == first {
            body.to_owned()
        } else {
            plain.clone()
        }
    } else {
        raw.split_off(split)
    };
    add(n, 1, &raw, &rest);
    add(n + 1, run.repeat - (n - first) - 1, tag, &plain);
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
    for group in cells.chunk_by_mut(|a, b| a.row == b.row) {
        let row = group[0].row;
        let r = containing(&rows, row);
        let columns = r
            .map(|r| cell_runs(xml, spans, r.span))
            .transpose()?
            .unwrap_or_default();
        let mut next = end(&columns);
        let mut tail = String::new();
        // A row padded by an earlier addition starts with one blank cell.
        // Appending a one-column gap writes an explicit repeat of one;
        // splitting a larger gap leaves the repeat implicit.
        let mut wire: Vec<_> = group
            .iter()
            .map(|c| (c.index, c.column, c.previous_rows))
            .collect();
        wire.sort_unstable();
        if r.is_none() && wire[0].2 > row {
            if group[0].column != 0 {
                tail.push_str("<table:table-cell/>");
            }
            next = 1;
        }
        let mut ones = Vec::new();
        let mut width = next;
        for (_, col, _) in wire {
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
                if !same_bindings(xml, spans, frame, owner) {
                    return Err(litchi_core::Error::Unsupported(
                        "moving the drawing would change or lose an XML namespace binding".into(),
                    ));
                }
            }
            if let (Some(r), Some(c)) = (r, c) {
                let cell = &spans[c.span];
                if cell.local != "table-cell" {
                    return Err(litchi_core::Error::Unsupported(
                        "the anchor is a covered cell".into(),
                    ));
                }
                let change = super::insert(xml, cell, cell.close_start, std::mem::take(element))?;
                let change = within(xml, spans, c, *col, row == r.first, change)?;
                edits.push(within(xml, spans, r, row, true, change)?);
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
            if !tail.is_empty() {
                let s = &spans[r.span];
                let at = columns.last().map_or(s.close_start, |c| spans[c.span].end);
                let change = super::insert(xml, s, at, tail)?;
                edits.push(within(xml, spans, r, row, true, change)?);
            }
        } else {
            if row > next_row {
                appended.push_str(&bind(row_markup(row - next_row, &[], "", None)));
            }
            appended.push_str(&bind(format!("<table:table-row>{tail}</table:table-row>")));
            next_row = row + 1;
        }
    }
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
fn same_bindings(xml: &str, spans: &[Span], frame: usize, destination: usize) -> bool {
    use quick_xml::{
        Reader,
        events::Event,
        name::{NamespaceResolver, QName, ResolveResult},
    };
    let scope = |parent: Option<usize>| {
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
    let (Some(mut old), Some(mut new)) = (scope(span.parent), scope(Some(destination))) else {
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
