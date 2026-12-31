//! Writer distinguishes a structural redline from an edit of the entire
//! text in a cell with loext:text-changes-only on the row style.
use super::{
    Body, BodyEdits, ChangeType, HashMap, Kind, Node, Ns, Range, Result, Selected, direct_children,
    split, unsupported, xml,
};

fn structural(row: Node<'_>) -> Result<bool> {
    let Some(style) = row.automatic_style() else {
        return Ok(false);
    };
    let p = row.body().prefixes();
    let (_, inner) = split(style.xml());
    for (name, range) in direct_children(inner)? {
        if p.is(name.as_bytes(), Ns::Style, "table-row-properties") {
            return Ok(matches!(
                xml::attribute(split(&inner[range]).0, p, Ns::Loext, "text-changes-only")
                    .as_deref(),
                Some("false" | "0")
            ));
        }
    }
    Ok(false)
}

// All the nonempty paragraphs must disappear in this selection. Accepting
// just one of several cell deletions leaves the other changes in the row.
fn covered(
    row: Node<'_>,
    positions: &HashMap<&str, usize>,
    selected: &[Option<Selected<'_>>],
    reject: bool,
) -> Result<Option<usize>> {
    if !structural(row)? {
        return Ok(None);
    }
    let p = row.body().prefixes();
    let mut first = None;
    for cell in row.children() {
        if !matches!(cell.kind(), Kind::Cell | Kind::CoveredCell) {
            return Ok(None);
        }
        for para in cell.children() {
            if !matches!(para.kind(), Kind::Paragraph | Kind::Heading) {
                return Ok(None);
            }
            let text = &row.body().content()[para.content_range()];
            if text.is_empty() {
                continue;
            }
            let mut cursor = 0;
            let mut open = None;
            for (tag, span) in direct_children(text)? {
                let Some((Ns::Text, local @ (b"change-start" | b"change-end" | b"change"))) =
                    p.resolve(tag.as_bytes())
                else {
                    if open.is_some() {
                        continue;
                    }
                    return Ok(None);
                };
                let id = xml::attribute(&text[span.clone()], p, Ns::Text, "change-id")
                    .ok_or_else(unsupported)?;
                let Some(&i) = positions.get(id.as_ref()) else {
                    return Ok(None);
                };
                let kind = selected[i].as_ref().ok_or_else(unsupported)?.kind;
                if !matches!(
                    (kind, reject),
                    (ChangeType::Deletion, false) | (ChangeType::Insertion, true)
                ) {
                    return Ok(None);
                }
                first.get_or_insert(i);
                match local {
                    b"change-start" if span.start == cursor && open.is_none() => open = Some(i),
                    b"change-end" if open.take() == Some(i) => cursor = span.end,
                    b"change" if kind == ChangeType::Deletion && span.start == cursor => {
                        cursor = span.end
                    },
                    _ => return Err(unsupported()),
                }
            }
            if cursor != text.len() {
                return Ok(None);
            }
        }
    }
    Ok(first)
}

pub(super) fn remove(
    edits: &mut BodyEdits,
    body: Body<'_>,
    positions: &HashMap<&str, usize>,
    selected: &[Option<Selected<'_>>],
    reject: bool,
    blocked: &mut usize,
) -> Result<Vec<Range<usize>>> {
    let mut removed = Vec::new();
    if !body.content().contains("text-changes-only") {
        return Ok(removed);
    }
    for table in body.nodes().filter(|n| n.kind() == Kind::Table) {
        let mut rows = Vec::new();
        let mut total = 0;
        for row in table.children().filter(|n| n.kind() == Kind::Row) {
            total += 1;
            if let Some(i) = covered(row, positions, selected, reject)? {
                rows.push((row, i));
            }
        }
        if rows.is_empty() {
            continue;
        }
        if rows.len() == total {
            *blocked = rows[0].1;
            edits.remove(body, table.id()).map_err(|_| unsupported())?;
            removed.push(table.range());
        } else {
            for (row, i) in rows {
                *blocked = i;
                edits.remove(body, row.id()).map_err(|_| unsupported())?;
                removed.push(row.range());
            }
        }
    }
    removed.sort_unstable_by_key(|r| r.start);
    Ok(removed)
}
