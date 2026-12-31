//! Keep the origin of each merged cell at its first surviving row.
//! Paths name stored rows and cells. Repetition counts measure distances
//! across the grid without materializing the repeated rows or columns.

use super::super::{
    BTreeMap, Fragment, Kind, Node, NodeEdit, Ns, Replacement, Result, Splice, apply_attribute,
    comment::structure::{Moves, check_copy},
    start_tag_range, xml,
};
use super::{copies::Copies, unsupported};

pub(super) const HEIGHT: &str = "number-rows-spanned";
pub(super) const WIDTH: &str = "number-columns-spanned";
pub(super) const ROWS: &str = "number-rows-repeated";
pub(super) const COLS: &str = "number-columns-repeated";

pub(in crate::body::edit) fn merged(row: Node<'_>) -> bool {
    row.children()
        .any(|cell| cell.kind() == Kind::CoveredCell || count(cell, HEIGHT).is_ok_and(|n| n > 1))
}

pub(super) fn count(node: Node<'_>, key: &str) -> Result<usize> {
    match node.raw_attribute(Ns::Table, key) {
        None => Ok(1),
        Some(v) => v
            .trim()
            .parse::<u32>()
            .ok()
            .filter(|&n| n != 0)
            .map(|n| n as usize)
            .ok_or_else(grid_error),
    }
}

pub(super) fn grid_error() -> litchi_core::Error {
    unsupported(
        "repair the ODT table's inconsistent spans, repeats or covered cells before editing its rows",
    )
}

/// Horizontal merges travel intact with the row. Every covered cell
/// must belong to a preceding cell of this same row.
pub(in crate::body::edit) fn check_move(row: Node<'_>) -> Result<()> {
    let mut covered = 0usize;
    for cell in row.children() {
        if cell.kind() == Kind::CoveredCell {
            if let Some(rest) = covered.checked_sub(count(cell, COLS)?) {
                covered = rest;
                continue;
            }
        } else if count(cell, HEIGHT)? == 1 {
            covered = count(cell, WIDTH)? - 1;
            continue;
        }
        return Err(unsupported(
            "unmerge vertical cells in Writer before moving their row to another table",
        ));
    }
    Ok(())
}

struct Merge<'a> {
    origin: Node<'a>,
    column: usize,
    width: usize,
    remaining: usize,
    kept: usize,
    // First surviving covered cell and offset within its repeat.
    promote: Option<(Node<'a>, usize)>,
}

fn resized(node: Node<'_>, key: &str, count: usize) -> String {
    let mut tag = node.start_tag().to_owned();
    apply_attribute(
        &mut tag,
        node.body().prefixes(),
        Ns::Table,
        key,
        (count > 1).then(|| count.to_string()).as_deref(),
    );
    tag
}

fn append_copy(out: &mut String, node: Node<'_>, key: &str, count: usize) {
    if count > 0 {
        out.push_str(&resized(node, key, count));
        out.push_str(&node.xml()[node.start_tag().len()..]);
    }
}

/// A Writer placeholder can have a distinct style and empty styled paragraphs.
/// Replacing a field, annotation or extension here would silently lose it.
pub(super) fn check_placeholder(cell: Node<'_>) -> Result<()> {
    let p = cell.body().prefixes();
    let mut rest = cell.body().content()[cell.content_range()].trim();
    for child in cell.children() {
        if child.kind() != Kind::Paragraph
            || !child.body().content()[child.content_range()]
                .trim()
                .is_empty()
            || xml::attributes(child.start_tag()).any(|(k, _)| {
                !p.is(k.as_bytes(), Ns::Text, "style-name") && xml::declaration(k).is_none()
            })
        {
            break;
        }
        let Some(tail) = rest.strip_prefix(child.xml()) else {
            break;
        };
        rest = tail.trim_start();
    }
    if !rest.is_empty()
        || xml::attributes(cell.start_tag()).any(|(k, _)| {
            !p.is(k.as_bytes(), Ns::Table, COLS)
                && !p.is(k.as_bytes(), Ns::Table, "style-name")
                && xml::declaration(k).is_none()
        })
    {
        return Err(unsupported(
            "the covered ODT cell holds content or attributes. Unmerge it in Writer before editing the grid",
        ));
    }
    Ok(())
}

/// A repeated placeholder can cover several separate merges. Replace it
/// once, leaving the intervening covered slots in place.
fn promote(
    table: Node<'_>,
    mut changes: Vec<Merge<'_>>,
    edits: &BTreeMap<u32, NodeEdit>,
    proofs: &mut Copies,
    splices: &mut Vec<Splice>,
    moves: &mut Moves,
    inserts: &mut BTreeMap<usize, Vec<Fragment>>,
) -> Result<()> {
    let local_bindings =
        !changes.is_empty() && memchr::memmem::find(table.xml().as_bytes(), b"xmlns").is_some();
    changes.sort_unstable_by_key(|m| m.promote.map(|(cell, offset)| (cell.id(), offset)));
    let mut split = None;
    for group in changes.chunk_by(|a, b| a.promote.map(|p| p.0.id()) == b.promote.map(|p| p.0.id()))
    {
        let (cell, _) = group[0].promote.ok_or_else(grid_error)?;
        let row = cell.parent().ok_or_else(grid_error)?;
        check_placeholder(cell)?;
        let repeats = count(row, ROWS)?;
        if repeats > 1 && split != Some(row.id()) {
            let mut tail = String::new();
            append_copy(&mut tail, row, ROWS, repeats - 1);
            inserts
                .entry(row.range().end)
                .or_default()
                .insert(0, Fragment::Markup(tail));
            splices.push(Splice {
                range: start_tag_range(row),
                bytes: resized(row, ROWS, 1),
                start_tag: true,
            });
            split = Some(row.id());
        }
        let mut fragment = super::super::AuthoredXmlFragment::deletion();
        let mut next = 0;
        for merge in group {
            let (_, offset) = merge.promote.ok_or_else(grid_error)?;
            let gap = offset.checked_sub(next).ok_or_else(grid_error)?;
            if gap > 0 {
                fragment.append(proofs.cell(cell, resized(cell, COLS, gap))?);
            }
            let origin = merge.origin;
            let source = origin.parent().ok_or_else(grid_error)?;
            if local_bindings {
                check_copy(row.body().content(), origin.range(), cell.range().start).map_err(|_| {
                    unsupported("the ODT merge crosses different namespace bindings. Unmerge it before removing the first row")
                })?;
            }
            let at = fragment.bytes().len();
            let promoted =
                if let Some(edit) = edits.get(&origin.id().0).filter(|e| e.formula_edit()) {
                    // The whole formula cell is replaced when its result is cleared.
                    // A content-only relocation cannot carry the edited start tag.
                    let mut result = Vec::new();
                    super::super::node_splices(
                        origin.body(),
                        origin,
                        edit,
                        None,
                        &mut super::super::StyleAllocator::default(),
                        &mut result,
                        moves,
                    )?;
                    let change = result.pop().ok_or_else(grid_error)?;
                    let mut xml = change.bytes;
                    let end = xml::tag_end(xml.as_bytes(), 0).ok_or_else(grid_error)?;
                    let mut tag = xml[..end].to_owned();
                    apply_attribute(
                        &mut tag,
                        origin.body().prefixes(),
                        Ns::Table,
                        HEIGHT,
                        (merge.kept > 1).then(|| merge.kept.to_string()).as_deref(),
                    );
                    if change.start_tag {
                        proofs.cell(origin, tag)?
                    } else {
                        xml.replace_range(..end, &tag);
                        super::super::AuthoredXmlFragment::markup(xml.into_bytes())?
                    }
                } else {
                    proofs.cell(origin, resized(origin, HEIGHT, merge.kept))?
                };
            let at = at + xml::tag_end(promoted.bytes(), 0).ok_or_else(grid_error)?;
            fragment.append(promoted);
            // Record the copied content at its new position, after the
            // shortened start tag. The rest of the old row is still gone.
            let content = origin.content_range();
            if !content.is_empty() {
                moves.copied(&content, splices.len(), at);
                moves.removed(content.end..source.range().end);
            }
            next = offset
                .checked_add(count(origin, COLS)?)
                .ok_or_else(grid_error)?;
        }
        let rest = count(cell, COLS)?
            .checked_sub(next)
            .ok_or_else(grid_error)?;
        if rest > 0 {
            fragment.append(proofs.cell(cell, resized(cell, COLS, rest))?);
        }
        let bytes = proofs.record(cell.range(), fragment)?;
        splices.push(Splice {
            range: cell.range(),
            bytes,
            start_tag: false,
        });
    }
    Ok(())
}

pub(in crate::body::edit) fn repair(
    table: Node<'_>,
    edits: &mut BTreeMap<u32, NodeEdit>,
    inserts: &mut BTreeMap<usize, Vec<Fragment>>,
    proofs: &mut Copies,
    out: &mut Vec<Splice>,
    moves: &mut Moves,
) -> Result<()> {
    let mut active = Vec::<Merge<'_>>::new();
    let mut changes = Vec::new();
    let mut next = Vec::new();
    let mut previous = table.content_range().start;
    for row in table.children().filter(|n| n.kind() == Kind::Row) {
        let copies = count(row, ROWS)?;
        let removed = matches!(
            edits.get(&row.id().0).and_then(|e| e.replacement.as_ref()),
            Some(Replacement::Remove)
        );
        if !active.is_empty() {
            for (_, items) in inserts.range_mut(previous..=row.range().start) {
                for item in items {
                    match item {
                        Fragment::Row(markup) => extend(table, markup, &mut active)?,
                        Fragment::Copy(..) => {
                            return Err(unsupported(
                                "the destination cuts through a vertical ODT merge. Move the row before or after the merge",
                            ));
                        },
                        Fragment::Markup(_) => {},
                    }
                }
            }
        }
        previous = row.range().end;
        let mut above = active.drain(..).peekable();
        let mut column = 0usize;
        let mut covered_until = 0usize;
        for cell in row
            .children()
            .filter(|n| matches!(n.kind(), Kind::Cell | Kind::CoveredCell))
        {
            let repeats = count(cell, COLS)?;
            let end = column.checked_add(repeats).ok_or_else(grid_error)?;
            if cell.kind() == Kind::CoveredCell {
                while let Some(mut merge) = above.next_if(|m| m.column < end) {
                    if merge.column != covered_until {
                        return Err(grid_error());
                    }
                    covered_until = merge
                        .column
                        .checked_add(merge.width)
                        .ok_or_else(grid_error)?;
                    merge.remaining = merge.remaining.checked_sub(copies).ok_or_else(grid_error)?;
                    if !removed {
                        if merge.kept == 0 {
                            merge.promote = Some((cell, merge.column - column));
                        }
                        merge.kept = merge.kept.checked_add(copies).ok_or_else(grid_error)?;
                    }
                    if merge.remaining > 0 {
                        next.push(merge);
                    } else if merge.promote.is_some() {
                        changes.push(merge);
                    } else if merge.kept != 0 && merge.kept != count(merge.origin, HEIGHT)? {
                        // A shifted formula can change the same start tag.
                        if let Some(edit) = edits
                            .get_mut(&merge.origin.id().0)
                            .filter(|e| e.formula_edit())
                        {
                            edit.attributes.push((
                                Ns::Table,
                                HEIGHT,
                                (merge.kept > 1).then(|| merge.kept.to_string()),
                            ));
                        } else {
                            out.push(Splice {
                                range: start_tag_range(merge.origin),
                                bytes: resized(merge.origin, HEIGHT, merge.kept),
                                start_tag: !merge.origin.is_empty_element(),
                            });
                        }
                    }
                }
                if covered_until < end {
                    return Err(grid_error());
                }
            } else {
                if column != covered_until || above.peek().is_some_and(|m| m.column < end) {
                    return Err(grid_error());
                }
                let height = count(cell, HEIGHT)?;
                let width = count(cell, WIDTH)?;
                if repeats > 1 && width > 1 {
                    return Err(grid_error());
                }
                covered_until = column
                    .checked_add(width.max(repeats))
                    .ok_or_else(grid_error)?;
                if height > 1 {
                    if copies != 1 {
                        return Err(grid_error());
                    }
                    next.push(Merge {
                        origin: cell,
                        column,
                        width: width.max(repeats),
                        remaining: height - 1,
                        kept: usize::from(!removed),
                        promote: None,
                    });
                }
            }
            column = end;
        }
        if above.next().is_some() || column != covered_until {
            return Err(grid_error());
        }
        drop(above);
        std::mem::swap(&mut active, &mut next);
    }
    if !active.is_empty() {
        return Err(grid_error());
    }
    promote(table, changes, edits, proofs, out, moves, inserts)
}

/// At an insertion point the active intervals are exactly the cells
/// straddling the new row. Leave all other generated cells editable.
fn extend(table: Node<'_>, markup: &mut String, active: &mut [Merge<'_>]) -> Result<()> {
    let p = table.body().prefixes();
    let columns = super::super::table_columns(table);
    let mut covered = vec![false; columns];
    for m in active {
        if m.kept != 0 {
            let end = m.column.checked_add(m.width).ok_or_else(grid_error)?;
            covered
                .get_mut(m.column..end)
                .ok_or_else(grid_error)?
                .fill(true);
            m.kept = m.kept.checked_add(1).ok_or_else(grid_error)?;
        }
    }
    let style = xml::attribute(markup, p, Ns::Table, "style-name");
    let mut updated = String::new();
    super::super::render_row(&mut updated, p, columns, style.as_deref(), &covered);
    *markup = updated;
    Ok(())
}
