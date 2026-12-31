//! Transform a Writer table by physical grid position. The source index stays
//! immutable. A covered slot carries its origin through the permutation, so a
//! cut through a merge can split it without losing or doubling the value.
use super::super::{
    AuthoredXmlFragment as Fragment, Body, BodyEdits, Claim, Kind, MAX_GENERATED_CELLS,
    MAX_PACKAGE_BYTES, Node, NodeId, Ns, Result, Splice, apply_attribute,
    comment::structure::{Moves, check_copy},
    direct_children, node, node_splices, xml,
};
use super::{
    copies::Copies,
    rows::{COLS, HEIGHT, ROWS, WIDTH, check_placeholder, count, grid_error},
    unsupported,
};

/// A structural edit in a table or one of its rows. Indices start at zero.
/// A move's destination refers to the sequence after removal.
#[derive(Debug, Clone, Copy)]
#[doc(hidden)]
pub enum GridEdit {
    Insert(usize),
    Remove(usize),
    Move { from: usize, to: usize },
    MoveRow { from: usize, to: usize },
    CopyRow { from: usize, to: usize },
}

impl BodyEdits {
    pub(crate) fn edit_grid(
        &mut self,
        body: Body<'_>,
        parent: NodeId,
        edit: GridEdit,
    ) -> Result<()> {
        let target = node(body, parent)?;
        let table = match target.kind() {
            Kind::Table => target,
            Kind::Row if !matches!(edit, GridEdit::MoveRow { .. } | GridEdit::CopyRow { .. }) => {
                target.parent().ok_or_else(grid_error)?
            },
            _ => {
                return Err(unsupported(
                    "choose a Writer table for a column or row, or a row for a cell",
                ));
            },
        };
        if matches!(edit, GridEdit::Move { from, to } | GridEdit::MoveRow { from, to } if from == to)
        {
            return Ok(());
        }
        if self.grid.is_some() {
            return Err(unsupported(
                "commit the previous Writer grid edit before changing the next position",
            ));
        }
        self.claim(body, table.id(), table.range(), Claim::Whole)?;
        self.grid = Some((table.id(), parent, edit));
        Ok(())
    }
}

// BODY is never a cell. It marks a new blank or a slot outside a merge.
#[derive(Clone, Copy, PartialEq, Eq)]
struct Slot {
    source: NodeId,
    owner: NodeId,
    width: usize,
    height: usize,
}

const BLANK: Slot = Slot {
    source: NodeId::BODY,
    owner: NodeId::BODY,
    width: 1,
    height: 1,
};

#[derive(Clone)]
pub(in crate::body::edit) struct Row<'a> {
    source: Node<'a>,
    repeat: usize,
    slots: Vec<Slot>,
    copy: bool,
}

fn cells(row: Node<'_>) -> impl Iterator<Item = Node<'_>> {
    row.children()
        .filter(|n| matches!(n.kind(), Kind::Cell | Kind::CoveredCell))
}

fn read(table: Node<'_>) -> Result<Vec<Row<'_>>> {
    let mut rows = Vec::new();
    let mut above = Vec::<(NodeId, usize)>::new();
    let mut budget = MAX_PACKAGE_BYTES / size_of::<Slot>();
    let mut y = 0usize;
    for row in table.children().filter(|n| n.kind() == Kind::Row) {
        let repeat = count(row, ROWS)?;
        let next = y.checked_add(repeat).ok_or_else(grid_error)?;
        let mut slots = Vec::new();
        for cell in cells(row) {
            let n = count(cell, COLS)?;
            let col = slots.len();
            let end = col.checked_add(n).ok_or_else(grid_error)?;
            budget = budget.checked_sub(n).ok_or_else(grid_error)?;
            if end > MAX_GENERATED_CELLS {
                return Err(grid_error());
            }
            if cell.kind() == Kind::Cell {
                let w = count(cell, WIDTH)?;
                let h = count(cell, HEIGHT)?;
                if w > 1 || h > 1 {
                    let right = col.checked_add(w).ok_or_else(grid_error)?;
                    if n > 1 || repeat > 1 && h > 1 || right > MAX_GENERATED_CELLS {
                        return Err(grid_error());
                    }
                    above.resize(above.len().max(right), (NodeId::BODY, 0));
                    for edge in &mut above[col..right] {
                        if edge.1 > y {
                            return Err(grid_error());
                        }
                        *edge = (
                            cell.id(),
                            if h == 1 {
                                next
                            } else {
                                y.checked_add(h).ok_or_else(grid_error)?
                            },
                        );
                    }
                }
            }
            for x in col..end {
                let owner = match above.get(x) {
                    Some(&(id, until)) if until > y => {
                        if until < next {
                            return Err(grid_error());
                        }
                        id
                    },
                    _ => NodeId::BODY,
                };
                if (owner != NodeId::BODY && owner != cell.id())
                    != (cell.kind() == Kind::CoveredCell)
                {
                    return Err(grid_error());
                }
                slots.push(Slot {
                    source: cell.id(),
                    owner,
                    ..BLANK
                });
            }
        }
        if slots.is_empty()
            || rows
                .first()
                .is_some_and(|r: &Row<'_>| r.slots.len() != slots.len())
            || above.len() > slots.len()
        {
            return Err(grid_error());
        }
        rows.push(Row {
            source: row,
            repeat,
            slots,
            copy: false,
        });
        y = next;
    }
    if rows.is_empty() || above.iter().any(|e| e.1 > y) {
        return Err(grid_error());
    }
    Ok(rows)
}

// A run continues vertically exactly while the same merge covers the
// same columns. New rectangles that lack the original value start blank.
fn spans(rows: &mut [Row<'_>], removed: &mut [bool]) -> Result<()> {
    for y in 0..rows.len() {
        let mut x = 0;
        while x < rows[y].slots.len() {
            let owner = rows[y].slots[x].owner;
            if owner == NodeId::BODY || rows[y].slots[x].width == 0 {
                x += 1;
                continue;
            }
            let mut right = x + 1;
            while right < rows[y].slots.len() && rows[y].slots[right].owner == owner {
                right += 1;
            }
            let mut origin = None;
            let mut height = 0usize;
            let copy = rows[y].copy;
            for (i, r) in rows.iter_mut().enumerate().skip(y) {
                if i != y
                    && (copy
                        || r.copy
                        || x > 0 && r.slots[x - 1].owner == owner
                        || r.slots.get(right).is_some_and(|s| s.owner == owner)
                        || r.slots[x..right].iter().any(|s| s.owner != owner))
                {
                    break;
                }
                for (j, s) in r.slots[x..right].iter_mut().enumerate() {
                    if s.source == owner {
                        origin = Some((i, x + j));
                    }
                    s.width = 0;
                }
                height = height.checked_add(r.repeat).ok_or_else(grid_error)?;
            }
            let first = rows[y].slots[x].source;
            if let Some((i, j)) = origin {
                rows[i].slots[j].source = first;
                rows[y].slots[x].source = owner;
            } else {
                if first != NodeId::BODY {
                    check_placeholder(node(rows[y].source.body(), first)?)?;
                }
                if std::mem::take(&mut removed[owner.index()]) {
                    rows[y].slots[x].source = owner;
                }
            }
            if height > rows[y].repeat && rows[y].repeat > 1 {
                return Err(grid_error());
            }
            let top = &mut rows[y].slots[x];
            top.width = right - x;
            top.height = if height == rows[y].repeat { 1 } else { height };
            x = right;
        }
    }
    Ok(())
}

// A path counts stored children. Only the column command can address one
// slot inside a repeated cell. Other repeats do not affect a cell's path.
fn cell_position(row: &Row<'_>, edit: GridEdit) -> Result<GridEdit> {
    let mut edges = Vec::new();
    let mut i = 0;
    for run in row.slots.chunk_by(|a, b| a.source == b.source) {
        edges.push(i);
        i += run.len();
    }
    edges.push(i);
    let slot = |i: usize| edges.get(i).copied().ok_or_else(grid_error);
    let single = |i: usize| -> Result<usize> {
        let start = slot(i)?;
        if slot(i.saturating_add(1))? != start + 1 {
            return Err(unsupported(
                "split the repeated cell in Writer before moving or removing one copy",
            ));
        }
        Ok(start)
    };
    Ok(match edit {
        GridEdit::Insert(at) => GridEdit::Insert(slot(at)?),
        GridEdit::Remove(at) => GridEdit::Remove(single(at)?),
        GridEdit::Move { from, to } => GridEdit::Move {
            from: single(from)?,
            to: if to > from {
                slot(to.saturating_add(1))? - 1
            } else {
                slot(to)?
            },
        },
        _ => return Err(grid_error()),
    })
}

fn shift(row: &mut Row<'_>, edit: GridEdit, single: bool, removed: &mut [bool]) -> Result<()> {
    let n = row.slots.len();
    let slots = &mut row.slots;
    match edit {
        GridEdit::Insert(i) if i <= n => {
            let mut blank = BLANK;
            if !single && i > 0 && i < n && slots[i - 1].owner == slots[i].owner {
                blank.owner = slots[i].owner;
            }
            slots.insert(i, blank);
        },
        GridEdit::Remove(i) if i < n => {
            let cell = slots.remove(i);
            removed[cell.source.index()] = true;
            if single {
                slots.push(BLANK);
            }
        },
        GridEdit::Move { from, to } if from < n && to < n => {
            let cell = slots.remove(from);
            slots.insert(to, cell);
        },
        _ => return Err(grid_error()),
    }
    Ok(())
}

pub(in crate::body::edit) fn apply(
    edits: &mut BodyEdits,
    table: Node<'_>,
    parent: NodeId,
    edit: GridEdit,
    proofs: &mut Copies,
    out: &mut Vec<Splice>,
    moves: &mut Moves,
) -> Result<()> {
    let body = table.body();
    let mut rows = read(table)?;
    let n = rows.len();
    let width = rows[0].slots.len();
    let mut removed = vec![false; body.tree().len()];
    match edit {
        GridEdit::MoveRow { from, to } if from < n && to < n => {
            let row = rows.remove(from);
            rows.insert(to, row);
        },
        GridEdit::CopyRow { from, to } if from < n && to <= n => {
            let mut row = rows[from].clone();
            check_copy_row(row.source)?;
            row.copy = true;
            rows.insert(to, row);
        },
        GridEdit::CopyRow { .. } | GridEdit::MoveRow { .. } => return Err(grid_error()),
        _ if parent == table.id() => {
            columns(table, width, edit, out)?;
            for row in &mut rows {
                shift(row, edit, false, &mut removed)?;
            }
        },
        _ => {
            let mut found = None;
            for row in &mut rows {
                if row.source.id() == parent {
                    if row.repeat != 1 {
                        return Err(unsupported(
                            "split the repeated row or cells in Writer before shifting a single cell",
                        ));
                    }
                    let action = cell_position(row, edit)?;
                    found = Some(action);
                    shift(row, action, true, &mut removed)?;
                    if n == 1 && matches!(action, GridEdit::Remove(_)) {
                        row.slots.pop();
                    }
                } else if matches!(edit, GridEdit::Insert(_)) {
                    row.slots.push(BLANK);
                }
            }
            let edit = found.ok_or_else(grid_error)?;
            if matches!(edit, GridEdit::Insert(_)) {
                columns(table, width, GridEdit::Insert(width), out)?;
            } else if n == 1 && matches!(edit, GridEdit::Remove(_)) {
                columns(table, width, edit, out)?;
            }
        },
    }
    spans(&mut rows, &mut removed)?;
    edits.refresh_results(body, &rows, false)?;
    // Only a pasted row can have two distinct expressions for one source.
    let mut copied = None;
    if let GridEdit::CopyRow { to, .. } = edit
        && rows[to].source.xml().contains(":formula")
    {
        let mut plan = Box::new(BodyEdits {
            grid: edits.grid,
            ..BodyEdits::default()
        });
        plan.refresh_results(body, &rows, true)?;
        copied = Some(plan);
    }
    for (i, _) in removed.into_iter().enumerate().filter(|(_, gone)| *gone) {
        let original = node(body, NodeId(i as u32))?;
        if original.kind() == Kind::CoveredCell {
            check_placeholder(original)?;
        }
        if original.protected_cell() {
            return Err(unsupported(
                "unprotect the Writer cell before deleting its contents",
            ));
        }
        moves.removed(original.range());
        edits.removed_pictures(original);
    }
    let mut targets = table
        .children()
        .filter(|r| r.kind() == Kind::Row)
        .peekable();
    let mut after = table.content_range().start;
    let local = table.xml().contains("xmlns");
    for row in rows {
        let dest = if row.copy {
            let at = targets.peek().map_or(after, |r| r.range().start);
            at..at
        } else {
            let range = targets.next().ok_or_else(grid_error)?.range();
            after = range.end;
            range
        };
        if local && dest.start != row.source.range().start {
            check_copy(body.content(), row.source.range(), dest.start)?;
        }
        let plan = copied.as_deref_mut().filter(|_| row.copy).unwrap_or(edits);
        write_row(&row, dest, plan, proofs, out, moves)?;
    }
    Ok(())
}

fn write_row(
    row: &Row<'_>,
    dest: std::ops::Range<usize>,
    edits: &mut BodyEdits,
    proofs: &mut Copies,
    out: &mut Vec<Splice>,
    moves: &mut Moves,
) -> Result<()> {
    let body = row.source.body();
    let p = body.prefixes();
    let mut original = cells(row.source);
    let mut cursor = row.source.range().start;
    let mut offset = 0;
    let mut changes = Vec::new();
    let mut tail = Fragment::deletion();
    for run in row
        .slots
        .chunk_by(|a, b| a == b && a.source != NodeId::BODY)
    {
        let slot = run[0];
        let place = original.next();
        let range = place.map_or_else(
            || {
                let end = row.source.content_range().end;
                end..end
            },
            |c| c.range(),
        );
        offset += range.start - cursor;
        cursor = range.end;
        let fragment = if slot.source == NodeId::BODY {
            let mut tag = String::new();
            p.tag(
                &mut tag,
                "<",
                Ns::Table,
                if slot.width == 0 {
                    "covered-table-cell"
                } else {
                    "table-cell"
                },
                "",
            );
            if slot.width > 1 {
                super::super::push_attribute(
                    &mut tag,
                    p,
                    Ns::Table,
                    WIDTH,
                    &slot.width.to_string(),
                );
            }
            if slot.height > 1 {
                super::super::push_attribute(
                    &mut tag,
                    p,
                    Ns::Table,
                    HEIGHT,
                    &slot.height.to_string(),
                );
            }
            if slot.width == 0 {
                tag.push_str("/>");
            } else {
                p.tag(&mut tag, "><", Ns::Text, "p", "/>");
                p.tag(&mut tag, "</", Ns::Table, "table-cell", ">");
            }
            Fragment::markup(tag.into_bytes())?
        } else {
            let cell = node(body, slot.source)?;
            if cell.parent().is_none_or(|n| n.id() != row.source.id()) {
                check_copy(body.content(), cell.range(), range.start)?;
            }
            let mut pending = Vec::new();
            for (&id, edit) in edits.nodes.range(slot.source.0..) {
                let target = node(body, NodeId(id))?;
                if target.range().start >= cell.range().end {
                    break;
                }
                if edit.formula_edit() {
                    node_splices(
                        body,
                        target,
                        edit,
                        None,
                        &mut edits.styles,
                        &mut pending,
                        moves,
                    )?;
                }
            }
            // Combine a rewritten expression with any span change in one tag.
            let own = pending
                .first()
                .is_some_and(|s| s.range.start == cell.range().start)
                .then(|| pending.remove(0));
            let xml = own.as_ref().map_or(cell.xml(), |s| s.bytes.as_str());
            let start = xml::tag_end(xml.as_bytes(), 0).ok_or_else(grid_error)?;
            let mut tag = xml[..start].to_owned();
            for (key, n) in [
                (WIDTH, slot.width.max(1)),
                (HEIGHT, slot.height),
                (COLS, run.len()),
            ] {
                if count(cell, key)? != n {
                    apply_attribute(
                        &mut tag,
                        p,
                        Ns::Table,
                        key,
                        (n > 1).then(|| n.to_string()).as_deref(),
                    );
                }
            }
            // When the merge is cut, expose the placeholder's own formatting
            // and empty paragraphs. Only the element's name changes.
            let expose = slot.width > 0 && cell.kind() == Kind::CoveredCell;
            if expose {
                tag = tag.replacen("covered-table-cell", "table-cell", 1);
            }
            if !row.copy {
                moves.copied(&cell.content_range(), out.len(), offset + tag.len());
            }
            if own.as_ref().is_some_and(|s| !s.start_tag) {
                tag.push_str(&xml[start..]);
                Fragment::markup(tag.into_bytes())?
            } else if pending.is_empty() && (!expose || cell.is_empty_element()) {
                proofs.cell(cell, tag)?
            } else {
                let mut nested = Vec::new();
                if expose {
                    nested.push((
                        cell.content_range().end..cell.range().end,
                        Fragment::end_tag(super::super::end_tag(&tag).into_bytes())?,
                    ));
                }
                for change in pending {
                    let bytes = change.bytes.into_bytes();
                    let fragment = if change.start_tag {
                        Fragment::start_tag(bytes)?
                    } else {
                        Fragment::markup(bytes)?
                    };
                    nested.push((change.range, fragment));
                }
                if tag != cell.start_tag() {
                    nested.push((
                        super::super::start_tag_range(cell),
                        Fragment::start_tag(tag.into_bytes())?,
                    ));
                }
                proofs.copy(cell, &mut nested)?
            }
        };
        offset += fragment.bytes().len();
        if place.is_none() {
            tail.append(fragment);
        } else if &body.content().as_bytes()[range.clone()] != fragment.bytes() {
            changes.push((range, fragment));
        }
    }
    for cell in original {
        changes.push((cell.range(), Fragment::deletion()));
    }
    if !tail.bytes().is_empty() {
        let at = row.source.content_range().end;
        changes.push((at..at, tail));
    }
    let fragment = proofs.copy(row.source, &mut changes)?;
    let bytes = proofs.record(dest.clone(), fragment)?;
    out.push(Splice {
        range: dest,
        bytes,
        start_tag: false,
    });
    Ok(())
}

// Split a repeated declaration only at an edit boundary. Column widths,
// default styles and unknown attributes travel with their declaration.
fn columns(table: Node<'_>, width: usize, edit: GridEdit, out: &mut Vec<Splice>) -> Result<()> {
    let body = table.body();
    let content = &body.content()[table.content_range()];
    let p = body.prefixes();
    let mut ranges = Vec::new();
    let mut slots = Vec::new();
    for (name, range) in direct_children(content)? {
        if matches!(
            p.resolve(name.as_bytes()),
            Some((
                Ns::Table,
                b"table-columns" | b"table-header-columns" | b"table-column-group"
            ))
        ) {
            return Err(unsupported(
                "ungroup the column declarations in Writer before changing this grid",
            ));
        }
        if !p.is(name.as_bytes(), Ns::Table, "table-column") {
            continue;
        }
        let tag = &content[range.clone()];
        let repeats = xml::attribute(tag, p, Ns::Table, COLS)
            .map_or(Ok(1), |v| v.parse::<usize>())
            .map_err(|_| grid_error())?;
        if repeats == 0 || repeats > width.saturating_sub(slots.len()) {
            return Err(grid_error());
        }
        slots.resize(slots.len() + repeats, ranges.len());
        ranges.push(range);
    }
    if slots.is_empty() && matches!(edit, GridEdit::Insert(_)) {
        let at = table.content_range().start;
        let mut tag = String::new();
        p.tag(&mut tag, "<", Ns::Table, "table-column", "");
        super::super::push_attribute(&mut tag, p, Ns::Table, COLS, &(width + 1).to_string());
        tag.push_str("/>");
        out.push(Splice {
            range: at..at,
            bytes: tag,
            start_tag: false,
        });
        return Ok(());
    }
    if width == MAX_GENERATED_CELLS && matches!(edit, GridEdit::Insert(_)) {
        return Err(unsupported(
            "the table already has 16384 columns. Split it in Writer before adding another column",
        ));
    }
    if slots.len() != width {
        return Err(unsupported(
            "declare one column per grid position in Writer before changing the table width",
        ));
    }
    match edit {
        GridEdit::Insert(i) if i <= width => slots.insert(i, slots[i.min(width - 1)]),
        GridEdit::Remove(i) if i < width && width > 1 => {
            slots.remove(i);
        },
        GridEdit::Remove(_) if width == 1 => {
            return Err(unsupported(
                "remove the whole table instead of deleting its only column",
            ));
        },
        GridEdit::Move { from, to } if from < width && to < width => {
            let col = slots.remove(from);
            slots.insert(to, col);
        },
        _ => return Err(grid_error()),
    }
    let base = table.content_range().start;
    let mut runs = slots.chunk_by(|a, b| a == b);
    for (idx, range) in ranges.iter().enumerate() {
        let mut bytes = String::new();
        for run in runs.by_ref() {
            let source = &content[ranges[run[0]].clone()];
            let end = xml::tag_end(source.as_bytes(), 0).ok_or_else(grid_error)?;
            let mut tag = source[..end].to_owned();
            let n = run.len();
            if xml::attribute(&tag, p, Ns::Table, COLS)
                .as_deref()
                .unwrap_or("1")
                .parse()
                != Ok(n)
            {
                apply_attribute(
                    &mut tag,
                    p,
                    Ns::Table,
                    COLS,
                    (n > 1).then(|| n.to_string()).as_deref(),
                );
            }
            bytes.push_str(&tag);
            bytes.push_str(&source[end..]);
            if idx + 1 < ranges.len() {
                break;
            }
        }
        out.push(Splice {
            range: base + range.start..base + range.end,
            bytes,
            start_tag: false,
        });
    }
    Ok(())
}

fn check_copy_row(row: Node<'_>) -> Result<()> {
    let mut reader = quick_xml::Reader::from_str(row.xml());
    loop {
        match reader.read_event().map_err(|_| grid_error())? {
            quick_xml::events::Event::Start(t) | quick_xml::events::Event::Empty(t) => {
                if matches!(
                    t.local_name().as_ref(),
                    b"annotation" | b"annotation-end" | b"note" | b"change-start" | b"change-end"
                ) || t.attributes().any(|a| {
                    a.is_ok_and(|a| {
                        matches!(
                            a.key.local_name().as_ref(),
                            b"id" | b"name" | b"change-id" | b"continue-list" | b"list-id"
                        )
                    })
                }) {
                    return Err(unsupported(
                        "copy this row in Writer to assign new identities to its named or tracked content",
                    ));
                }
            },
            quick_xml::events::Event::Eof => return Ok(()),
            _ => {},
        }
    }
}

impl Row<'_> {
    // A copy leaves the original as the target of existing references.
    // Only the first slot of each horizontal span has a Writer address.
    pub(in crate::body::edit) fn addresses(&self) -> impl Iterator<Item = (usize, NodeId)> + '_ {
        self.slots
            .iter()
            .enumerate()
            .filter(|&(x, s)| {
                !self.copy && (s.width > 0 || x == 0 || self.slots[x - 1].owner != s.owner)
            })
            .map(|(_, s)| s.source)
            .enumerate()
    }
}
