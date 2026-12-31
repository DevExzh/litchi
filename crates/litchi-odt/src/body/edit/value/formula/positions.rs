//! Follow the original cell identities through Writer table edits. The result
//! cache depends on the cells read, not on the spelling of their addresses.

use super::{Address, Area, Body, Grid, Kind, Node, NodeId, Ns};
use crate::body::edit::{
    BodyEdits, Fragment, Replacement,
    table::grid::{GridEdit, Row},
};
use std::fmt::Write;

pub(in crate::body::edit::value) struct Positions<'a> {
    grid: &'a Grid,
    destinations: Vec<Option<Address>>,
    renamed: Vec<bool>,
    unresolved: Vec<bool>,
    single: Option<(usize, usize, GridEdit)>,
    blank: bool,
    // Merged cells that change their size. They widen a range at its edge.
    resized: Vec<Area>,
    // Each swapped row with the row that takes its place.
    swaps: Vec<(Address, Address)>,
    copy: Option<(usize, usize, usize)>,
}

impl<'a> Positions<'a> {
    pub(in crate::body::edit::value) fn new(
        grid: &'a Grid,
        body: Body<'_>,
        edits: &BodyEdits,
        rows: &[Row<'_>],
        copying: bool,
    ) -> Self {
        let mut map = Self {
            grid,
            destinations: vec![None; grid.cells.len()],
            renamed: Vec::new(),
            unresolved: Vec::new(),
            single: None,
            blank: false,
            resized: Vec::new(),
            swaps: Vec::new(),
            copy: None,
        };
        let mut nested = Vec::new();
        for (table, source) in body.nodes().filter(|n| n.kind() == Kind::Table).enumerate() {
            let edit = edits.nodes.get(&source.id().0);
            map.renamed.push(edit.is_some_and(|e| {
                e.attributes.iter().any(|(ns, key, v)| {
                    *ns == Ns::Table
                        && *key == "name"
                        && v.as_deref() != source.raw_attribute(*ns, key).as_deref()
                })
            }));
            map.unresolved.push(false);
            if edit.is_some_and(|e| matches!(e.replacement, Some(Replacement::Remove)))
                && !edits
                    .inserts
                    .values()
                    .flatten()
                    .any(|f| matches!(f,Fragment::Copy(_, id) if *id == source.id()))
            {
                continue;
            }
            if let Some(parent) = std::iter::successors(source.parent(), |n| n.parent())
                .find(|n| n.kind() == Kind::Cell)
            {
                nested.push((table, parent.id()));
            }
            if let Some((id, parent, action)) = edits.grid
                && id == source.id()
            {
                map.unresolved[table] = source.children().any(|n| {
                    n.kind() == Kind::Row && n.start_tag().contains("number-rows-repeated")
                });
                if parent != id {
                    let index = source
                        .children()
                        .filter(|n| n.kind() == Kind::Row)
                        .position(|n| n.id() == parent);
                    map.single = index.map(|row| (table, row, action));
                }
                if copying && let GridEdit::CopyRow { from, to } = action {
                    map.copy = Some((table, from, to));
                }
                map.blank = matches!(action, GridEdit::Insert(_));
                for (id, width, height) in rows.iter().flat_map(Row::sizes) {
                    if let Some(area) = grid.address(id)
                        && (area.last.col - area.first.col + 1 != width
                            || area.last.row - area.first.row + 1 != height)
                    {
                        map.resized.push(area);
                    }
                }
                for (row, line) in rows.iter().enumerate() {
                    for (col, (cell, occurrence)) in line.addresses() {
                        if let Some(base) = grid.place(cell) {
                            let i = base + occurrence;
                            if grid.cells.get(i).is_some_and(|&(_, id)| id == cell) {
                                map.destinations[i] = Some(Address { table, row, col });
                            } else {
                                // The bounded source index stopped expanding repeats.
                                map.unresolved[table] = true;
                            }
                        }
                    }
                }
            } else {
                map.rows(body, edits, table, source);
            }
        }
        // A container can move into a later table. Resolve it after recording
        // every destination, from the outermost tables inwards.
        for (table, parent) in nested {
            if map.destination(parent).is_none() {
                for row in &grid.tables[table].rows {
                    if let Some(&first) = row.first() {
                        let i = grid.place(first).expect("indexed cell");
                        map.destinations[i..i + row.len()].fill(None);
                    }
                }
            }
        }
        map
    }

    // Walk the same insertion boundaries and replacements as the splice
    // writer, including a row moved to the very end of another table.
    fn rows(&mut self, body: Body<'_>, edits: &BodyEdits, table: usize, source: Node<'_>) {
        let mut row = 0;
        // The new place of each row that stays.
        let mut kept = Vec::new();
        let mut before = source.content_range().start;
        let end = source.content_range().end;
        for target in source
            .children()
            .filter(|n| n.kind() == Kind::Row)
            .map(Some)
            .chain([None])
        {
            let start = target.map_or(end, |n| n.range().start);
            for (_, items) in edits.inserts.range(before..=start) {
                for item in items {
                    match item {
                        Fragment::Row(_) => self.blank = true,
                        Fragment::Copy(_, id)
                            if body.node(*id).is_some_and(|n| n.kind() == Kind::Row) =>
                        {
                            self.row(body, *id, table, row, false)
                        },
                        _ => continue,
                    }
                    row += 1;
                }
            }
            let Some(target) = target else { break };
            before = target.range().end;
            match edits
                .nodes
                .get(&target.id().0)
                .and_then(|e| e.replacement.as_ref())
            {
                Some(Replacement::Remove) => {
                    // A vertical merge survives in the next row.
                    self.row(body, target.id(), table, row, true);
                    kept.push(None);
                    continue;
                },
                Some(Replacement::Bytes(_, id)) => {
                    let from = body.node(*id).and_then(|n| n.children().next());
                    if let Some(from) = from.and_then(|cell| self.grid.address(cell.id())) {
                        self.swaps
                            .push((Address { table, row, col: 0 }, from.first));
                    }
                    self.row(body, *id, table, row, false);
                },
                None => self.row(body, target.id(), table, row, false),
            }
            kept.push(Some(row));
            row += 1;
        }
        if row == kept.len() && !kept.contains(&None) {
            return;
        }
        for &(area, _) in self.grid.table_cells(table) {
            let height = area.last.row - area.first.row;
            let place = |row: usize| kept.get(row).copied().flatten();
            if height != 0 && place(area.first.row).map(|row| row + height) != place(area.last.row)
            {
                self.resized.push(area);
            }
        }
    }

    fn row(&mut self, body: Body<'_>, id: NodeId, table: usize, row: usize, removed: bool) {
        let Some(at) = body
            .node(id)
            .and_then(|n| n.children().find_map(|c| self.grid.address(c.id())))
        else {
            return;
        };
        let cells = &self.grid.tables[at.first.table].rows[at.first.row];
        let start = self.grid.place(cells[0]).expect("indexed cell");
        for col in 0..cells.len() {
            let i = start + col;
            let area = self.grid.cells[i].0;
            if !removed || area.last.row > area.first.row {
                self.destinations[i] = Some(Address { table, row, col });
            }
        }
    }

    fn destination(&self, id: NodeId) -> Option<Address> {
        self.destinations[self.grid.place(id)?]
    }

    fn endpoint(&self, at: Address) -> Option<Address> {
        self.destinations[self.grid.slot(at)?]
    }

    // Return whether a result still reads the same inputs. Write only tokens
    // that changed, retaining whitespace, operators and qualified endpoints.
    pub(in crate::body::edit::value) fn follow(
        &self,
        cell: Node<'_>,
        expr: &str,
        readers: &mut Vec<(Area, NodeId)>,
    ) -> (Option<String>, bool) {
        let grid = self.grid;
        let owner = cell.id();
        let at = grid.address(owner).expect("indexed formula").first;
        let here = at.table;
        // A repeated formula remains as long as one of its copies does.
        let first = grid.place(owner).expect("indexed formula");
        let copies = grid.addresses(owner).count();
        let Some(dest) = self.destinations[first..first + copies]
            .iter()
            .flatten()
            .next()
            .map(|a| a.table)
        else {
            return (None, true);
        };
        let mut out = String::new();
        let mut cursor = 0;
        let mut valid = true;
        let mut quoted = false;
        let mut tokens = expr.split('<');
        let mut before = tokens.next().unwrap_or_default();
        let mut start = 0;
        for token in tokens {
            quoted ^= before.matches('"').count() % 2 != 0;
            start += before.len() + 1;
            let prefix = before.trim_end();
            before = token;
            if quoted {
                continue;
            }
            let Some((reference, _)) = token.split_once('>') else {
                continue;
            };
            // Writer continues to move the surviving end of a broken range.
            let partial;
            let missing_first = reference.contains("?:");
            let missing_last = reference.ends_with(":?");
            let target = if missing_first {
                partial = reference.replacen("?:", "", 1);
                &partial
            } else {
                reference.strip_suffix(":?").unwrap_or(reference)
            };
            let Some([a, b]) = grid.points(here, target) else {
                continue;
            };
            if self.unresolved[a.table] {
                valid = false;
                continue;
            }
            valid &= !missing_first && !missing_last;
            let Some(area) = grid.bounds([a, b]) else {
                continue;
            };
            readers.push((area, owner));
            // Writer keeps the old qualifier on rename and invalidates the result.
            let (mut left, mut right) = (self.endpoint(a), self.endpoint(b));
            if self.renamed[a.table] && reference.contains('.') {
                (left, right) = (None, None);
            } else if let Some((table, from, to)) = self.copy
                && (at.table, at.row) == (table, from)
                && a.table == table
            {
                // Writer pastes local references relative to the copied row.
                // Qualified links into another table remain absolute.
                let translate = |p: Address| {
                    let row = (p.row + to).checked_sub(from)?;
                    let old = if row == to {
                        from
                    } else {
                        row - usize::from(row > to)
                    };
                    grid.cell(Address { row: old, ..p })?;
                    Some(Address { row, ..p })
                };
                let pair = (translate(a), translate(b));
                valid &= (a.row == from && b.row == from) || pair == (left, right);
                (left, right) = pair;
            }
            if let (Some(l), Some(r)) = (left, right) {
                if l.table != r.table {
                    valid = false;
                    continue;
                }
                if a != b {
                    valid &= self.same_range(area, [a, b], [l, r])
                        || self.blank
                            && !self.resized.iter().any(|cell| cell.overlaps(area))
                            && (self.single.is_none() || a.row == b.row)
                            && blank_preserves(cell, prefix, &expr[start + reference.len() + 1..]);
                }
            } else {
                valid = false;
            }
            if left == Some(a) && right == Some(b) && here == dest {
                continue;
            }
            let table = left.or(right).map_or(a.table, |p| p.table);
            let qualified = reference.contains('.') || table != dest;
            let name = &grid.tables[table].name;
            if qualified && name.is_empty() {
                valid = false;
                continue;
            }
            out.push_str(&expr[cursor..start]);
            if qualified {
                out.push_str(name);
                out.push('.');
            }
            point(&mut out, left.filter(|_| !missing_first));
            if let Some((_, tail)) = reference.split_once(':') {
                out.push(':');
                if tail.contains('.') {
                    out.push_str(name);
                    out.push('.');
                }
                point(&mut out, right.filter(|_| !missing_last));
            }
            cursor = start + reference.len();
        }
        if cursor == 0 {
            return (None, valid);
        }
        out.push_str(&expr[cursor..]);
        (Some(out), valid)
    }

    fn same_range(&self, area: Area, [a, b]: [Address; 2], [l, r]: [Address; 2]) -> bool {
        // A shift in just one row may change the middle of a rectangle
        // without moving either endpoint.
        if let Some((table, row, edit)) = self.single
            && table == a.table
            && a.row != b.row
            && (area.first.row..=area.last.row).contains(&row)
        {
            return match edit {
                GridEdit::Insert(i) | GridEdit::Remove(i) => i > area.last.col,
                GridEdit::Move { from, to } => {
                    from.min(to) > area.last.col || from.max(to) < area.first.col
                },
                _ => false,
            };
        }
        if self.resized.iter().any(|cell| cell.overlaps(area)) {
            return false;
        }
        // A row from outside can take a place inside without moving a corner.
        let within = |at: Address, p: Address, q: Address| {
            at.table == p.table && (p.row.min(q.row)..=p.row.max(q.row)).contains(&at.row)
        };
        let mut swaps = self.swaps.iter();
        if swaps.any(|&(at, from)| within(at, l, r) != within(from, a, b)) {
            return false;
        }
        let same = |x: usize, y: usize, u: usize, v: usize| (x == v && y == u) || x + v == y + u;
        same(a.row, b.row, l.row, r.row) && same(a.col, b.col, l.col, r.col)
    }
}

// Empty slots count as zero. A sum is unchanged. For other aggregates
// the result alone is enough only if it belongs to that exact aggregate.
fn blank_preserves(cell: Node<'_>, prefix: &str, rest: &str) -> bool {
    let op = prefix
        .rsplit(|c: char| !c.is_ascii_alphabetic())
        .next()
        .unwrap_or_default();
    if op.eq_ignore_ascii_case("SUM") {
        return true;
    }
    if prefix.strip_prefix("ooow:").map(str::trim) != Some(op) || !rest.trim().is_empty() {
        return false;
    }
    let Some(value) = cell
        .raw_attribute(Ns::Office, "value")
        .and_then(|v| v.parse::<f64>().ok())
    else {
        return false;
    };
    (op.eq_ignore_ascii_case("MAX") && value >= 0.0)
        || (op.eq_ignore_ascii_case("MIN") && value <= 0.0)
        || (op.eq_ignore_ascii_case("MEAN") && value == 0.0)
}

fn point(out: &mut String, address: Option<Address>) {
    let Some(a) = address else {
        out.push('?');
        return;
    };
    fn letters(out: &mut String, i: usize) {
        if i >= 52 {
            letters(out, i / 52 - 1);
        }
        let digit = (i % 52) as u8;
        out.push(char::from(if digit < 26 {
            b'A' + digit
        } else {
            b'a' + digit - 26
        }));
    }
    letters(out, a.col);
    let _ = write!(out, "{}", a.row + 1);
}
