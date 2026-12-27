//! Insert a drawing in one logical cell. Split only its containing runs.
use super::super::{
    Group, MAX_COLUMNS, MAX_ROWS, RowRun, Span, Splice, after_rows, cell_runs, invalid, row_markup,
    row_runs, run_markup, runs,
};
use litchi_core::Result;

fn containing(runs: &[RowRun], n: u32) -> Option<&RowRun> {
    runs.iter().find(|r| n >= r.first && n - r.first < r.repeat)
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
    let repeat = super::fields::name(xml, spans, run.span, repeat)?
        .ok_or_else(|| super::invalid_error("missing repeat count"))?;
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
    let markup = run_markup(xml, span, run.first, run.repeat, &repeat, &parts)?;
    Ok((span.start..span.end, runs::split_markup(markup)?))
}

pub(in crate::advanced::sheet_features) fn insert(
    xml: &str,
    spans: &[Span],
    table: usize,
    (row, col): (u32, u32),
    element: String,
) -> Result<Splice> {
    if row >= MAX_ROWS || col >= MAX_COLUMNS {
        return invalid("the anchor is outside the worksheet");
    }
    let rows = row_runs(xml, spans, table)?;
    let r = containing(&rows, row);
    let cells = r
        .map(|r| cell_runs(xml, spans, r.span))
        .transpose()?
        .unwrap_or_default();
    let after = |runs: &[RowRun]| runs.last().map_or(0, |r| r.first.saturating_add(r.repeat));
    let bind = |markup| super::bind(markup, xml, "table", super::TABLE);
    let mut markup = String::new();
    if col > after(&cells) {
        markup = bind(format!(
            r#"<table:table-cell table:number-columns-repeated="{}"/>"#,
            col - after(&cells)
        ));
    }
    if let Some(r) = r {
        let s = &spans[r.span];
        let edit = if let Some(c) = containing(&cells, col) {
            let cell = &spans[c.span];
            if cell.local != "table-cell" {
                return Err(litchi_core::Error::Unsupported(
                    "the anchor is a covered cell".into(),
                ));
            }
            let change = super::insert(xml, cell, cell.close_start, element)?;
            within(xml, spans, c, col, row == r.first, change)?
        } else {
            let at = cells.last().map_or(s.close_start, |c| spans[c.span].end);
            super::insert(
                xml,
                s,
                at,
                markup + &bind(format!("<table:table-cell>{element}</table:table-cell>")),
            )?
        };
        return within(xml, spans, r, row, true, edit);
    }
    let gap = if row > after(&rows) {
        bind(row_markup(row - after(&rows), &[], "", None))
    } else {
        String::new()
    };
    let row = gap
        + &bind(format!(
            "<table:table-row>{markup}<table:table-cell>{element}</table:table-cell></table:table-row>"
        ));
    super::insert(xml, &spans[table], after_rows(spans, table), row)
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
    let at = *drawing_spans(&xml, &spans, sheet, kind)?
        .get(index)
        .ok_or_else(|| invalid_error("ODS drawing is missing"))?;
    let span = &spans[at];
    if !span
        .parent
        .is_some_and(|i| is_element(&spans[i], TABLE, "table-cell"))
    {
        return Err(litchi_core::Error::Unsupported(
            "cannot detach a grouped picture".into(),
        ));
    }
    // A binding on a source cell or row disappears on relocation. Carry
    // these declarations with the frame, respecting nearer declarations.
    let mut inherited = std::collections::BTreeMap::new();
    let mut parent = span.parent;
    while let Some(i) = parent.filter(|&i| i != table) {
        let owner = &spans[i];
        if xml[owner.start..owner.tag_end].contains("xmlns") {
            for (prefix, uri) in crate::advanced::root_namespace_bindings(&xml, &spans, i)? {
                inherited.entry(prefix).or_insert(uri);
            }
        }
        parent = owner.parent;
    }
    let raw = &xml[span.start..span.end];
    let markup = if inherited.is_empty() {
        raw.to_owned()
    } else {
        let declared = crate::advanced::root_namespace_bindings(&xml, &spans, at)?
            .into_iter()
            .map(|(p, _)| p)
            .collect();
        crate::advanced::bind_fragment_namespaces(raw, &inherited, &declared)?
    };
    let insertion = insert(&xml, &spans, table, cell, markup.clone())?;
    if insertion.0.contains(&span.start) {
        // Both changes occupy a single repeated cell or row. Split its
        // content after detaching the frame, then publish one replacement.
        let mut detached = xml.clone();
        detached.replace_range(span.start..span.end, "");
        let detached_spans = super::scan(&detached)?;
        let mut moved = insert(&detached, &detached_spans, table, cell, markup)?;
        moved.0.end += span.end - span.start;
        return splice_sheet(source, vec![moved], limit);
    }
    splice_sheet(
        source,
        vec![(span.start..span.end, Vec::new()), insertion],
        limit,
    )
}
