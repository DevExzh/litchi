//! Splice one span and split its enclosing physical repetitions as needed.

use super::super::{
    Group, MAX_COLUMNS, MAX_ROWS, Splice, after_rows, bind, cell_runs, escape_xml, row_markup,
    row_runs, run_markup, select_sheet, set_attr, splice_sheet, tag_parts,
};
use super::{Change, Result, Run, Span, Styles, TEXT, attribute, paragraphs, parse, scan};
use crate::advanced::{OFFICE, TABLE, invalid, resolved_attribute, start_qname};
use crate::worksheet::validation::{MAX_TEXT_BYTES, validate_text};

#[inline(never)]
pub(crate) fn edit(
    source: &[u8],
    xml: &str,
    common: Option<&str>,
    sheet: &str,
    (row, col): (u32, u32),
    change: &Change,
    limit: usize,
) -> Result<(Vec<u8>, usize)> {
    if row >= MAX_ROWS || col >= MAX_COLUMNS {
        return invalid("ODS run lies outside the grid");
    }
    if let Some(text) = &change.text {
        validate_text(text, "run text")?;
        if text.bytes().any(|b| matches!(b, b'\n' | b'\r' | b'\t'))
            || text.as_bytes().windows(2).any(|pair| pair == b"  ")
        {
            return Err(super::unsupported(
                "ODS run text cannot preserve line breaks, tabs or repeated spaces",
            ));
        }
    }
    let spans = scan(xml)?;
    super::check_prefix(xml, &spans)?;
    let table = select_sheet(xml, &spans, sheet)?;
    let rows = row_runs(xml, &spans, table)?;
    let r = rows
        .iter()
        .rev()
        .find(|r| r.first <= row)
        .filter(|r| row - r.first < r.repeat);
    let cells = match r {
        Some(r) => cell_runs(xml, &spans, r.span)?,
        None => Vec::new(),
    };
    let c = cells
        .iter()
        .rev()
        .find(|c| c.first <= col)
        .filter(|c| col - c.first < c.repeat);
    let mut edits = Vec::new();
    let (index, markup, range) = if change.clear_cell {
        if c.is_none() {
            return invalid("missing ODS rich cell");
        }
        (0, String::new(), None)
    } else {
        let styles = std::sync::Arc::new(Styles::read(xml, &spans, common)?);
        let mut expansion = MAX_TEXT_BYTES;
        let runs = match c {
            Some(c) => parse(xml, &spans, c.span, &styles, &mut expansion)?,
            None => Vec::new(),
        };
        let index = change.index.unwrap_or(runs.len());
        let target = runs.get(index);
        if index > runs.len() || (!change.insert && target.is_none()) {
            return invalid("ODS run position is out of range");
        }
        let markup = inline(xml, &spans, &styles, target, change, &mut edits)?;
        (index, markup, target.map(|r| r.range.clone()))
    };
    let (range, cell) = if let Some(c) = c {
        let s = &spans[c.span];
        // The converter uses compact aliases for table and office attributes.
        let ty = resolved_attribute(xml, &spans, c.span, OFFICE, "value-type")?;
        if s.local != "table-cell"
            || resolved_attribute(xml, &spans, c.span, TABLE, "formula")?.is_some()
            || ty.as_deref().is_some_and(|v| v != "string")
            || resolved_attribute(xml, &spans, c.span, OFFICE, "string-value")?.is_some()
        {
            return invalid("ODS runs require an ordinary text cell");
        }
        let (tag, body) = if change.clear_cell {
            clear(xml, &spans, c.span)?
        } else {
            let original = &xml[s.start..s.tag_end];
            let tag = if ty.is_some() {
                original.to_owned()
            } else {
                set_attr(original, "office:value-type", Some("string"))?
            };
            let mut replacement = markup;
            let range = if let Some(range) = range {
                if change.insert {
                    range.start..range.start
                } else {
                    range
                }
            } else if let Some(p) = paragraphs(&spans, c.span).last().map(|i| &spans[i]) {
                if p.end == p.tag_end {
                    replacement = format!(
                        "{}>{replacement}</{}>",
                        &xml[p.start..p.tag_end - 2],
                        start_qname(xml, p)?
                    );
                    p.start..p.end
                } else {
                    p.close_start..p.close_start
                }
            } else {
                replacement = bind(format!("<text:p>{replacement}</text:p>"), xml, "text", TEXT);
                s.close_start..s.close_start
            };
            replace_child(xml, s, tag, range, &replacement)?
        };
        let cell = run_markup(
            xml,
            s,
            c.first,
            c.repeat,
            "table:number-columns-repeated",
            &[Group {
                first: col,
                length: 1,
                tag,
                body,
            }],
        )?;
        (s.start..s.end, cell)
    } else {
        let at = r.map_or(0, |r| spans[r.span].close_start);
        let end = cells.last().map_or(0, |c| c.first.saturating_add(c.repeat));
        let gap = if col > end {
            format!(
                "<table:table-cell table:number-columns-repeated=\"{}\"/>",
                col - end
            )
        } else {
            String::new()
        };
        let p = bind(format!("<text:p>{markup}</text:p>"), xml, "text", TEXT);
        (
            at..at,
            format!("{gap}<table:table-cell office:value-type=\"string\">{p}</table:table-cell>"),
        )
    };
    if let Some(r) = r {
        let s = &spans[r.span];
        if r.repeat == 1 && s.tag_end != s.end {
            edits.push((range, cell.into_bytes()));
        } else {
            let (tag, body) =
                replace_child(xml, s, xml[s.start..s.tag_end].to_owned(), range, &cell)?;
            let part = Group {
                first: row,
                length: 1,
                tag,
                body,
            };
            let markup = run_markup(
                xml,
                s,
                r.first,
                r.repeat,
                "table:number-rows-repeated",
                &[part],
            )?;
            edits.push((s.start..s.end, markup.into_bytes()));
        }
    } else {
        let at = after_rows(&spans, table);
        let end = rows.last().map_or(0, |r| r.first.saturating_add(r.repeat));
        let mut markup = if row > end {
            row_markup(row - end, &[], "", None)
        } else {
            String::new()
        };
        markup.push_str(&format!("<table:table-row>{cell}</table:table-row>"));
        let sheet = &spans[table];
        if let Some(start) = xml[sheet.start..sheet.end].strip_suffix("/>") {
            let name = start_qname(xml, sheet)?;
            let replacement = format!(
                r#"{start}><table:table-column table:number-columns-repeated="{}"/>{markup}</{name}>"#,
                col + 1
            );
            edits.push((sheet.start..sheet.end, replacement.into_bytes()));
        } else {
            edits.push((at..at, markup.into_bytes()));
        }
    }
    Ok((splice_sheet(source, edits, limit)?, index))
}

// Both a row and a cell can be self-closing before its first child is added.
#[inline(never)]
fn replace_child(
    xml: &str,
    s: &Span,
    mut tag: String,
    range: std::ops::Range<usize>,
    child: &str,
) -> Result<(String, String)> {
    if tag.ends_with("/>") {
        tag.remove(tag.len() - 2);
        return Ok((tag, format!("{child}</{}>", start_qname(xml, s)?)));
    }
    let body = [&xml[s.tag_end..range.start], child, &xml[range.end..s.end]].concat();
    Ok((tag, body))
}

// Remove only the addressed paragraphs. Notes and other direct cell
// children are independent of the string and retain their original bytes.
#[cold]
fn clear(xml: &str, spans: &[Span], cell: usize) -> Result<(String, String)> {
    let s = &spans[cell];
    let (name, mut attrs, empty) = tag_parts(&xml[s.start..s.tag_end])?;
    attrs.retain(|(key, _)| {
        !matches!(
            key.as_str(),
            "office:value-type" | "calcext:value-type" | "table:style-name"
        )
    });
    let mut body = String::new();
    let mut start = s.tag_end;
    for p in paragraphs(spans, cell) {
        body.push_str(&xml[start..spans[p].start]);
        start = spans[p].end;
    }
    body.push_str(&xml[start..s.end]);
    Ok((super::super::render_tag(&name, &attrs, empty), body))
}

fn inline(
    xml: &str,
    spans: &[Span],
    styles: &Styles,
    target: Option<&Run>,
    change: &Change,
    edits: &mut Vec<Splice>,
) -> Result<String> {
    let old = target.filter(|_| !change.insert);
    let span = old.and_then(|r| r.span).map(|i| &spans[i]);
    let name = span
        .map(|s| attribute(xml, s, b"text:style-name"))
        .transpose()?
        .flatten();
    let style = styles.derive(xml, spans, name.as_deref(), &change.properties, edits)?;
    let mut tag = span.map_or("<text:span>", |s| &xml[s.start..s.tag_end]);
    let qname = if let Some(span) = span {
        start_qname(xml, span)?
    } else {
        "text:span"
    };
    let opened;
    if let Some(t) = tag.strip_suffix("/>") {
        opened = format!("{t}>");
        tag = &opened;
    }
    let mut tag = set_attr(tag, "text:style-name", style.as_deref())?;
    if span.is_none() {
        tag = bind(tag, xml, "text", TEXT)
    }
    let raw = old
        .map(|r| span.map_or(&xml[r.range.clone()], |s| &xml[s.tag_end..s.close_start]))
        .unwrap_or_default();
    if raw.contains('<')
        && (span.is_none()
            || change.text.is_some()
            || raw
                .as_bytes()
                .windows(b":span".len())
                .any(|w| w == b":span"))
    {
        return invalid("cannot overwrite nested ODS run markup");
    }
    let text = change.text.as_deref().map(escape_xml);
    if change.insert && text.as_deref().is_none_or(str::is_empty) {
        return invalid("a new ODS run needs text");
    }
    Ok(format!("{tag}{}</{qname}>", text.as_deref().unwrap_or(raw)))
}
