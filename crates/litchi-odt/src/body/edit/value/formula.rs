//! Writer uses angled references and a space after an aggregate name.
//! Resolve both endpoints against the original table, once per document.

use super::{Body, Kind, Node, NodeId, Ns};
use std::collections::HashMap;

#[derive(Debug, Default)]
pub(in crate::body) struct Grid {
    names: HashMap<String, Option<NodeId>>,
    rows: HashMap<NodeId, Vec<Vec<NodeId>>>,
    positions: HashMap<NodeId, Address>,
    levels: std::sync::OnceLock<HashMap<NodeId, usize>>,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash)]
pub(super) struct Address {
    pub table: NodeId,
    pub row: usize,
    pub col: usize,
}

#[derive(Clone, Copy)]
pub(super) struct Area {
    pub first: Address,
    pub last: Address,
}

impl Area {
    pub(super) fn contains(self, at: Address) -> bool {
        self.first.table == at.table
            && (self.first.row..=self.last.row).contains(&at.row)
            && (self.first.col..=self.last.col).contains(&at.col)
    }
}

impl Grid {
    fn build(body: Body<'_>) -> Self {
        let mut grid = Self::default();
        for table in body.nodes().filter(|n| n.kind() == Kind::Table) {
            let id = table.id();
            if let Some(name) = table.raw_attribute(Ns::Table, "name") {
                grid.names
                    .entry(name.into_owned())
                    .and_modify(|v| *v = None)
                    .or_insert(Some(id));
            }
            let mut rows = Vec::new();
            for row in table.children().filter(|r| r.kind() == Kind::Row) {
                let mut cells = Vec::new();
                for cell in row
                    .children()
                    .filter(|c| matches!(c.kind(), Kind::Cell | Kind::CoveredCell))
                {
                    let pos = Address {
                        table: id,
                        row: rows.len(),
                        col: cells.len(),
                    };
                    grid.positions.insert(cell.id(), pos);
                    cells.push(cell.id());
                }
                rows.push(cells);
            }
            grid.rows.insert(id, rows);
        }
        grid
    }

    pub(super) fn of(body: Body<'_>) -> &Grid {
        body.tree()
            .writer_grid
            .get_or_init(|| Box::new(Self::build(body)))
    }
    pub(super) fn address(&self, id: NodeId) -> Option<Address> {
        self.positions.get(&id).copied()
    }
    pub(super) fn cell(&self, at: Address) -> Option<NodeId> {
        self.rows.get(&at.table)?.get(at.row)?.get(at.col).copied()
    }

    fn point(&self, table: NodeId, s: &str) -> Option<Address> {
        let (table, local) = if let Some((name, local)) = s.rsplit_once('.') {
            (self.names.get(name).copied().flatten()?, local)
        } else {
            (table, s)
        };
        let n = local.bytes().take_while(u8::is_ascii_uppercase).count();
        let (col, row) = local.split_at(n);
        if col.is_empty() || row.starts_with('0') || !row.bytes().all(|c| c.is_ascii_digit()) {
            return None;
        }
        let col = col.bytes().try_fold(0usize, |a, b| {
            a.checked_mul(26)?.checked_add(usize::from(b - b'A' + 1))
        })?;
        Some(Address {
            table,
            row: row.parse::<usize>().ok()?.checked_sub(1)?,
            col: col - 1,
        })
    }
    pub(super) fn area(&self, table: NodeId, text: &str) -> Option<Area> {
        let (from, to) = text
            .split_once(':')
            .map_or((text, None), |(a, b)| (a, Some(b)));
        let first = self.point(table, from)?;
        let last = if let Some(to) = to {
            self.point(first.table, to)?
        } else {
            first
        };
        (first.table == last.table && first.row <= last.row && first.col <= last.col)
            .then_some(Area { first, last })
    }
}

impl Node<'_> {
    /// Convert an arithmetic expression or an aggregate over a Writer range.
    /// Returns no expression for unsupported syntax or a missing target.
    #[must_use]
    pub fn writer_formula(self, text: &str) -> Option<String> {
        let text = text.strip_prefix('=').unwrap_or(text).trim();
        if !super::CellValue::valid_formula(text) {
            return None;
        }
        let mut rest = text;
        let mut out = String::with_capacity(text.len());
        let mut operand = true;
        let mut depth = 0usize;
        while !rest.is_empty() {
            let c = rest.as_bytes()[0];
            if c.is_ascii_whitespace() {
                rest = rest.trim_start();
                continue;
            }
            if !operand {
                if c == b')' {
                    depth = depth.checked_sub(1)?;
                } else if matches!(c, b'+' | b'-' | b'*' | b'/') {
                    operand = true;
                } else {
                    return None;
                }
                out.push(char::from(c));
                rest = &rest[1..];
                continue;
            }
            if c == b'(' || c == b'-' {
                if c == b'-' && out.ends_with('-') {
                    return None;
                }
                if c == b'(' {
                    depth += 1;
                    if depth > 64 {
                        return None;
                    }
                }
                out.push(char::from(c));
                rest = &rest[1..];
                continue;
            }
            operand = false;
            if c.is_ascii_digit() {
                let n = rest
                    .bytes()
                    .take_while(|b| b.is_ascii_digit() || *b == b'.')
                    .count();
                super::number(&rest[..n])?;
                out.push_str(&rest[..n]);
                rest = &rest[n..];
                continue;
            }
            let n = rest.bytes().take_while(u8::is_ascii_alphabetic).count();
            let aggregate = ["SUM", "MIN", "MAX", "MEAN"].into_iter().find(|k| {
                rest[..n].eq_ignore_ascii_case(k)
                    && !rest.as_bytes().get(n).is_some_and(u8::is_ascii_digit)
            });
            let mut parens = false;
            if let Some(op) = aggregate {
                rest = rest[n..].trim_start();
                if let Some(tail) = rest.strip_prefix('(') {
                    rest = tail.trim_start();
                    parens = true;
                }
                out.push_str(op);
                out.push(' ');
            }
            let raw = if let Some(tail) = rest.strip_prefix('<') {
                let (r, t) = tail.split_once('>')?;
                rest = t;
                r
            } else {
                let n = rest
                    .bytes()
                    .take_while(|b| b.is_ascii_alphanumeric() || matches!(*b, b':' | b'.' | b'_'))
                    .count();
                let r = &rest[..n];
                rest = &rest[n..];
                r
            };
            if raw.is_empty() || raw.contains(':') && aggregate.is_none() {
                return None;
            }
            let grid = Grid::of(self.body());
            let at = grid.address(self.id())?;
            let area = grid.area(at.table, raw)?;
            if area.contains(at) {
                return None;
            }
            for p in [area.first, area.last] {
                let target = self.body().node(grid.cell(p)?)?;
                if target.kind() != Kind::Cell {
                    return None;
                }
            }
            out.push('<');
            out.push_str(raw);
            out.push('>');
            if parens {
                rest = rest.trim_start().strip_prefix(')')?;
            }
        }
        (!operand && depth == 0 && out.len() <= 8192).then_some(out)
    }
}

// A later formula can be an input of an earlier one. Compute levels only
// for dumps that need them. A cycle has no valid cache publication order.
impl Grid {
    fn levels(&self, body: Body<'_>) -> HashMap<NodeId, usize> {
        let formulas = body
            .nodes()
            .filter(|n| {
                n.kind() == Kind::Cell && n.start_tag().contains(":formula") && n.has_cell_formula()
            })
            .filter_map(|n| {
                let at = self.address(n.id())?;
                Some(((at.table, at.row, at.col), n.id()))
            })
            .collect::<std::collections::BTreeMap<_, _>>();
        let mut readers = HashMap::<NodeId, Vec<NodeId>>::new();
        let mut counts = HashMap::new();
        let mut ready = Vec::new();
        let mut budget = 1_000_000_usize;
        for (&(table, _, _), &id) in &formulas {
            let mut count = 0usize;
            let Some(expr) = body.node(id).and_then(Node::cell_formula) else {
                continue;
            };
            for reference in expr.split('<').skip(1).filter_map(|s| s.split_once('>')) {
                let Some(area) = self.area(table, reference.0) else {
                    continue;
                };
                let a = area.first;
                let b = area.last;
                for (&(_, _, c), &input) in
                    formulas.range((a.table, a.row, a.col)..=(b.table, b.row, b.col))
                {
                    if budget == 0 {
                        return HashMap::new();
                    }
                    budget -= 1;
                    if c >= a.col && c <= b.col {
                        readers.entry(input).or_default().push(id);
                        count += 1;
                    }
                }
            }
            if count == 0 {
                ready.push(id);
            }
            counts.insert(id, count);
        }
        let mut levels = HashMap::new();
        let mut depth = 1;
        while !ready.is_empty() {
            for id in std::mem::take(&mut ready) {
                levels.insert(id, depth);
                for input in readers.remove(&id).unwrap_or_default() {
                    if let Some(n) = counts.get_mut(&input) {
                        *n -= 1;
                        if *n == 0 {
                            ready.push(input);
                        }
                    }
                }
            }
            depth += 1;
        }
        levels
    }
}

impl Node<'_> {
    /// The order of this cell's cached formula relative to its inputs.
    /// Missing for cycles or an unresolvable formula graph.
    #[doc(hidden)]
    #[must_use]
    pub fn formula_level(self) -> Option<usize> {
        let grid = Grid::of(self.body());
        grid.levels
            .get_or_init(|| grid.levels(self.body()))
            .get(&self.id())
            .copied()
    }
}

impl super::BodyEdits {
    // Follow the staged expressions as well as the source. Reject a cycle
    // before changing the target so warning mode can still write its value.
    pub(super) fn check_precedents(&self, cell: Node<'_>, expression: &str) -> super::Result<()> {
        if !expression.contains('<') {
            return Ok(());
        }
        let body = cell.body();
        let grid = Grid::of(body);
        let Some(target) = grid.address(cell.id()) else {
            return Err(super::unsupported("missing Writer cell address"));
        };
        let mut seen = std::collections::HashSet::new();
        let mut stack = vec![(target.table, std::borrow::Cow::Borrowed(expression))];
        let refused = |reason| {
            litchi_core::Error::Refused(litchi_core::edit::Refusal::new(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "odt.cell.formula",
                reason,
            ))
        };
        let mut left = 1_000_000;
        while let Some((table, expr)) = stack.pop() {
            for (token, _) in expr.split('<').skip(1).filter_map(|s| s.split_once('>')) {
                let Some(area) = grid.area(table, token) else {
                    continue;
                };
                if area.contains(target) {
                    return Err(refused("a Writer formula cannot depend on its own cell"));
                }
                if grid.cell(area.first).is_none() || grid.cell(area.last).is_none() {
                    continue;
                }
                for row in area.first.row..=area.last.row {
                    for col in area.first.col..=area.last.col {
                        if left == 0 {
                            return Err(refused(
                                "simplify the reference chain to check the Writer formula",
                            ));
                        }
                        left -= 1;
                        let Some(id) = grid.cell(Address {
                            table: area.first.table,
                            row,
                            col,
                        }) else {
                            continue;
                        };
                        if !seen.insert(id) {
                            continue;
                        }
                        let input = if self.inputs.contains_key(&id) {
                            self.nodes
                                .get(&id.0)
                                .and_then(|e| e.cell_value.as_ref())
                                .and_then(|v| v.formula.as_deref())
                                .map(std::borrow::Cow::Borrowed)
                        } else {
                            body.node(id).and_then(Node::cell_formula)
                        };
                        if let Some(input) = input {
                            stack.push((area.first.table, input));
                        }
                    }
                }
            }
        }
        Ok(())
    }
}
