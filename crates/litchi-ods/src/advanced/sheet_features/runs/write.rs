//! Splice one span and split its enclosing physical repetitions as needed.

use super::super::{
    Group, MAX_COLUMNS, MAX_ROWS, Splice, after_rows, bind, cell_runs, escape_xml, row_markup,
    row_runs, run_markup, select_sheet, set_attr, splice_sheet, tag_parts,
};
use super::{Change, Result, Styles, TEXT, attribute, paragraphs, parse, scan};
use crate::advanced::{invalid, start_qname};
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
    }
    let spans = scan(xml)?;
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
    let styles = Styles::read(xml, &spans, common)?;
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
    let mut edits = Vec::<Splice>::new();
    let old = target.filter(|_| !change.insert);
    let span = old.and_then(|r| r.span).map(|i| &spans[i]);
    let name = span
        .map(|s| attribute(xml, s, b"text:style-name"))
        .transpose()?
        .flatten();
    let style = styles.derive(xml, &spans, name.as_deref(), &change.properties, &mut edits)?;
    let mut tag = span.map_or("<text:span>", |s| &xml[s.start..s.tag_end]);
    let (qname, _, _) = tag_parts(tag)?;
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
    if raw.contains('<') && (span.is_none() || change.text.is_some() || raw.contains(":span")) {
        return invalid("cannot overwrite nested ODS run markup");
    }
    let text = change.text.as_deref().map(escape_xml);
    if change.insert && text.as_deref().is_none_or(str::is_empty) {
        return invalid("a new ODS run needs text");
    }
    let markup = format!("{tag}{}</{qname}>", text.as_deref().unwrap_or(raw));
    let (range, cell) = if let Some(c) = c {
        let s = &spans[c.span];
        if s.local != "table-cell"
            || attribute(xml, s, b"table:formula")?.is_some()
            || attribute(xml, s, b"office:value-type")?.is_some_and(|v| v != "string")
            || attribute(xml, s, b"office:string-value")?.is_some()
        {
            return invalid("ODS runs require an ordinary text cell");
        }
        let mut tag = set_attr(
            &xml[s.start..s.tag_end],
            "office:value-type",
            Some("string"),
        )?;
        let mut body = xml[s.tag_end..s.end].to_owned();
        let p = paragraphs(&spans, c.span).last().map(|i| &spans[i]);
        let mut replacement = markup;
        let range = if let Some(run) = target {
            if change.insert {
                run.range.start..run.range.start
            } else {
                run.range.clone()
            }
        } else if let Some(p) = p {
            if p.end == p.tag_end {
                replacement = format!(
                    "{}>{replacement}</{}>",
                    &xml[p.start..p.tag_end - 2],
                    tag_parts(&xml[p.start..p.tag_end])?.0
                );
                p.start..p.end
            } else {
                p.close_start..p.close_start
            }
        } else {
            if let Some(start) = tag.strip_suffix("/>") {
                body = format!("</{}>", tag_parts(&tag)?.0);
                tag = format!("{start}>");
            }
            replacement = bind(format!("<text:p>{replacement}</text:p>"), xml, "text", TEXT);
            s.close_start..s.close_start
        };
        body.replace_range(range.start - s.tag_end..range.end - s.tag_end, &replacement);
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
            let mut tag = xml[s.start..s.tag_end].to_owned();
            let mut body = xml[s.tag_end..s.end].to_owned();
            if let Some(open) = tag.strip_suffix("/>") {
                tag = format!("{open}>");
                body = format!("</{}>", start_qname(xml, s)?);
            }
            body.replace_range(range.start - s.tag_end..range.end - s.tag_end, &cell);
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
