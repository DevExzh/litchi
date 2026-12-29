//! Splice one span and split its enclosing physical repetitions as needed.

use super::super::{
    Group, MAX_COLUMNS, MAX_ROWS, Splice, after_rows, bind, cell_runs, drawing, row_markup,
    row_runs, run_markup, select_sheet, set_attr, splice_sheet,
};
use super::{Change, Result, Run, Span, Styles, TEXT, attribute, paragraphs, parse, scan};
use crate::advanced::{
    CALCEXT, OFFICE, TABLE, attribute_field, invalid, resolved_attribute, start_qname,
};
use crate::worksheet::validation::{MAX_TEXT_BYTES, validate_text};

#[cold]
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
        return invalid("ODS run outside the grid");
    }
    if let Some(text) = &change.text {
        validate_text(text, "run text")?;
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
    let direct = r.is_some_and(|r| r.repeat == 1)
        && c.is_some_and(|c| c.repeat == 1 && spans[c.span].end != spans[c.span].tag_end);
    let ty = if let Some(c) = c {
        let s = &spans[c.span];
        // The converter uses compact aliases for table and office attributes.
        let ty = resolved_attribute(xml, &spans, c.span, OFFICE, "value-type")?;
        if s.local != "table-cell"
            || resolved_attribute(xml, &spans, c.span, TABLE, "formula")?.is_some()
            || ty.as_deref().is_some_and(|v| v != "string")
            || resolved_attribute(xml, &spans, c.span, OFFICE, "string-value")?.is_some()
        {
            return Err(super::unsupported("ODS runs require an ordinary text cell"));
        }
        ty
    } else {
        None
    };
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
            return invalid("ODS run index out of range");
        }
        // Changing just the span tag also leaves its producer markup intact.
        if direct
            && !change.insert
            && change.text.is_none()
            && let Some(i) = target.and_then(|run| run.span)
            && target.is_some_and(|r| r.range.end == spans[i].end)
            && !super::descendants(&spans, i).any(|(_, s)| super::is_element(s, TEXT, "span"))
        {
            let span = &spans[i];
            let tag = span_tag(xml, &spans, &styles, Some(span), change, &mut edits)?;
            edits.push((span.start..span.tag_end, tag.into_bytes()));
            return publish(source, edits, limit, index);
        }
        let markup = inline(xml, &spans, &styles, target, change, &mut edits)?;
        (index, markup, target.map(|r| r.range.clone()))
    };
    let (range, cell) = if let Some(c) = c {
        let s = &spans[c.span];
        let (tag, body) = if change.clear_cell {
            let mut tag = xml[s.start..s.tag_end].to_owned();
            for (ns, local) in [
                (OFFICE, "value-type"),
                (CALCEXT, "value-type"),
                (TABLE, "style-name"),
            ] {
                if let Some(key) = attribute_field(xml, &spans, c.span, ns, local, true)? {
                    tag = set_attr(&tag, &key, None)?;
                }
            }
            let body = clear_paragraphs(xml, &spans, c.span, direct, &mut edits);
            if direct {
                edits.push((s.start..s.tag_end, tag.into_bytes()));
                return publish(source, edits, limit, index);
            }
            (tag, body)
        } else {
            let original = &xml[s.start..s.tag_end];
            let tag = if ty.is_some() {
                original.to_owned()
            } else {
                super::super::attributes::scope(xml, &spans, c.span)?.set(
                    original,
                    OFFICE,
                    "office:value-type",
                    Some("string"),
                )?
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
                    replacement =
                        format!("{}>{replacement}</text:p>", &xml[p.start..p.tag_end - 2]);
                    p.start..p.end
                } else {
                    p.close_start..p.close_start
                }
            } else {
                replacement = paragraph(xml, &replacement);
                s.close_start..s.close_start
            };
            if direct {
                if tag != original {
                    edits.push((s.start..s.tag_end, tag.into_bytes()));
                }
                edits.push((range, replacement.into_bytes()));
                return publish(source, edits, limit, index);
            }
            replace_child(xml, s, tag, range, &replacement)?
        };
        let cell = run_markup(
            xml,
            &spans,
            c,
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
        let p = paragraph(xml, &markup);
        (
            at..at,
            format!("{gap}<table:table-cell office:value-type=\"string\">{p}</table:table-cell>"),
        )
    };
    if let Some(r) = r {
        let s = &spans[r.span];
        if r.repeat == 1 && s.tag_end != s.end {
            edits.push((range, split_markup(cell)?));
        } else {
            let (tag, body) =
                replace_child(xml, s, xml[s.start..s.tag_end].to_owned(), range, &cell)?;
            let part = Group {
                first: row,
                length: 1,
                tag,
                body,
            };
            let markup = run_markup(xml, &spans, r, "table:number-rows-repeated", &[part])?;
            edits.push((s.start..s.end, split_markup(markup)?));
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
        if sheet.tag_end == sheet.end {
            markup = format!(
                r#"<table:table-column table:number-columns-repeated="{}"/>{markup}"#,
                col + 1
            );
        }
        edits.push(drawing::insert(xml, sheet, at, markup)?);
    }
    publish(source, edits, limit, index)
}

#[inline(never)]
fn publish(
    source: &[u8],
    edits: Vec<Splice>,
    limit: usize,
    index: usize,
) -> Result<(Vec<u8>, usize)> {
    Ok((splice_sheet(source, edits, limit)?, index))
}

#[inline(never)]
fn paragraph(xml: &str, text: &str) -> String {
    bind(format!("<text:p>{text}</text:p>"), xml, "text", TEXT)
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
fn clear_paragraphs(
    xml: &str,
    spans: &[Span],
    cell: usize,
    direct: bool,
    edits: &mut Vec<Splice>,
) -> String {
    let s = &spans[cell];
    let mut body = String::new();
    let mut start = s.tag_end;
    // Orphaned indentation would otherwise become the cleared cell's value.
    for p in paragraphs(spans, cell) {
        let p = &spans[p];
        let gap = &xml[start..p.start];
        if direct {
            if !gap.trim_ascii().is_empty() {
                start = p.start;
            }
            edits.push((start..p.end, Vec::new()));
        } else {
            body.push_str(gap);
        }
        start = p.end;
    }
    if !direct {
        body.push_str(&xml[start..s.end]);
    } else if start < s.close_start && xml[start..s.close_start].trim_ascii().is_empty() {
        edits.push((start..s.close_start, Vec::new()));
    }
    body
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
    let mut tag = span_tag(xml, spans, styles, span, change, edits)?;
    if tag.ends_with("/>") {
        tag.remove(tag.len() - 2);
    }
    if span.is_none() {
        tag = bind(tag, xml, "text", TEXT)
    }
    let raw = match (span, old) {
        (Some(s), _) => &xml[s.tag_end..s.close_start],
        (_, Some(r)) => &xml[r.range.clone()],
        _ => "",
    };
    let split = old.zip(span).is_some_and(|(run, s)| run.range.end != s.end);
    if raw.contains('<')
        && (span.is_none() || change.text.is_some() || split || raw.contains(":span"))
        && !only_controls(raw)
    {
        return Err(if change.text.is_some() {
            super::unsupported_property("text", "cannot overwrite nested ODS run markup")
        } else {
            super::unsupported("cannot overwrite nested ODS run markup")
        });
    }
    let text = change.text.as_deref().or_else(|| {
        old.filter(|_| split || span.is_none())
            .map(|r| r.text.as_ref())
    });
    match text {
        None | Some("") if change.insert => return invalid("a new ODS run needs text"),
        Some(text) => return styled_text(&tag, text),
        None => tag.push_str(raw),
    }
    tag.push_str("</text:span>");
    Ok(tag)
}

// Keep other inline markup and extension attributes out of text replacements.
pub(super) fn only_controls(raw: &str) -> bool {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(raw);
    loop {
        match reader.read_event() {
            Ok(Event::Empty(tag) | Event::Start(tag))
                if matches!(
                    tag.name().as_ref(),
                    b"text:s" | b"text:tab" | b"text:line-break"
                ) && tag
                    .attributes()
                    .all(|a| a.is_ok_and(|a| a.key.as_ref() == b"text:c")) => {},
            Ok(Event::End(_) | Event::GeneralRef(_) | Event::Text(_) | Event::CData(_)) => {},
            Ok(Event::Eof) => return true,
            _ => return false,
        }
    }
}

pub(crate) fn styled_text(tag: &str, text: &str) -> Result<String> {
    let mut out = String::new();
    for part in text.split_inclusive(['\t', '\n']) {
        crate::advanced::bounded_append(&mut out, tag, super::MAX_CONTENT_XML_BYTES)?;
        let plain = part.trim_end_matches(['\t', '\n']);
        out.push_str(&litchi_odf_common::text::inline(plain));
        out.push_str("</text:span>");
        if part.len() > plain.len() {
            out.push_str(if part.ends_with('\t') {
                super::TAB
            } else {
                super::BREAK
            });
        }
    }
    if text.is_empty() || text.ends_with(['\t', '\n']) {
        crate::advanced::bounded_append(&mut out, tag, super::MAX_CONTENT_XML_BYTES)?;
        out.push_str("</text:span>");
    }
    Ok(out)
}

fn span_tag(
    xml: &str,
    spans: &[Span],
    styles: &Styles,
    span: Option<&Span>,
    change: &Change,
    edits: &mut Vec<Splice>,
) -> Result<String> {
    let name = span
        .map(|s| attribute(xml, s, b"text:style-name"))
        .transpose()?
        .flatten();
    let style = styles.derive(xml, spans, name.as_deref(), &change.properties, edits)?;
    let raw_tag = span.map_or("<text:span>", |s| &xml[s.start..s.tag_end]);
    set_attr(raw_tag, "text:style-name", style.as_deref())
}

// The copies on either side of a split also become authored XML. Strip
// indentation only at row and cell level. Explicit references keep
// whitespace-only paragraph text distinct from that indentation.
#[cold]
pub(crate) fn split_markup(markup: String) -> Result<Vec<u8>> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(&markup);
    let offset = |n| {
        usize::try_from(n).map_err(|_| super::invalid_error("ODS XML position overflows usize"))
    };
    let mut depth = 0;
    // Each fragment starts with a row or a cell. Only those two elements
    // and a direct annotation can introduce structural indentation.
    let mut structural = 1;
    let mut paragraph = 0;
    let mut copied = 0;
    let mut out = Vec::new();
    loop {
        let at = offset(reader.buffer_position())?;
        match reader
            .read_event()
            .map_err(|_| super::invalid_error("invalid ODS split markup"))?
        {
            Event::Start(tag) => {
                depth += 1;
                if tag.name().as_ref() == b"text:p" {
                    paragraph = depth;
                } else if depth == structural + 1
                    && (tag.name().as_ref() == b"office:annotation"
                        || (depth == 2
                            && matches!(
                                tag.local_name().as_ref(),
                                b"table-cell" | b"covered-table-cell"
                            )))
                {
                    structural = depth;
                }
            },
            Event::End(_) => {
                if depth == paragraph {
                    paragraph = 0;
                }
                depth -= 1;
                if structural > 1 && depth < structural {
                    structural = depth;
                }
            },
            Event::Text(t)
                if (depth == structural || paragraph != 0)
                    && t.iter().all(u8::is_ascii_whitespace) =>
            {
                out.extend_from_slice(&markup.as_bytes()[copied..at]);
                if paragraph != 0 {
                    // XML normalizes both CRLF and a single CR to one LF.
                    let mut bytes = t.iter().copied().peekable();
                    while let Some(byte) = bytes.next() {
                        out.extend_from_slice(match byte {
                            b'\t' => b"&#9;".as_slice(),
                            b'\r' => {
                                bytes.next_if_eq(&b'\n');
                                b"&#10;"
                            },
                            b'\n' => b"&#10;",
                            _ => b"&#32;",
                        });
                    }
                }
                copied = offset(reader.buffer_position())?;
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if copied == 0 {
        return Ok(markup.into_bytes());
    }
    out.extend_from_slice(&markup.as_bytes()[copied..]);
    Ok(out)
}
