//! Writer uses angled references and a space after an aggregate name.
//! Resolve both endpoints against the original table, once per document.

pub(super) mod positions;

use super::{Body, Kind, Node, NodeId, Ns};

#[derive(Debug, Default)]
struct Table {
    name: String,
    rows: Vec<Vec<NodeId>>,
}

/// The cells of all tables under the addresses that Writer gives them.
#[derive(Debug, Default)]
pub(in crate::body) struct Grid {
    tables: Vec<Table>,
    /// In the order of the addresses.
    cells: Vec<(Area, NodeId)>,
    /// One more than the place in `cells` for each node, or zero.
    places: Vec<u32>,
    levels: std::sync::OnceLock<Vec<u32>>,
}

/// The table is its place among all tables of the document.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash, PartialOrd, Ord)]
pub(super) struct Address {
    pub table: usize,
    pub row: usize,
    pub col: usize,
}

/// Occupied grid slots, including the covered slots of a merged cell.
#[derive(Clone, Copy, Debug)]
pub(super) struct Area {
    pub first: Address,
    pub last: Address,
}

impl Area {
    fn overlaps(self, other: Area) -> bool {
        self.first.table == other.first.table
            && self.first.row <= other.last.row
            && other.first.row <= self.last.row
            && self.first.col <= other.last.col
            && other.first.col <= self.last.col
    }
    pub(super) fn contains(self, at: Area) -> bool {
        self.first.table == at.first.table
            && self.first.row <= at.first.row
            && at.last.row <= self.last.row
            && self.first.col <= at.first.col
            && at.last.col <= self.last.col
    }
}

fn span(cell: Node<'_>, name: &str) -> usize {
    if !cell.start_tag().contains("spanned") {
        return 1;
    }
    cell.raw_attribute(Ns::Table, name)
        .and_then(|n| n.parse().ok())
        .unwrap_or(1)
        .max(1)
}

// Writer gives each copy of a repeated cell an address of its own.
fn copies(cell: Node<'_>, spare: &mut usize) -> usize {
    let n = if cell.start_tag().contains("columns-repeated") {
        cell.raw_attribute(Ns::Table, "number-columns-repeated")
            .and_then(|n| n.parse().ok())
            .unwrap_or(1)
            .clamp(1, *spare + 1)
    } else {
        1
    };
    *spare -= n - 1;
    n
}

impl Grid {
    fn build(body: Body<'_>) -> Self {
        let mut grid = Self {
            places: vec![0; body.tree().len()],
            ..Self::default()
        };
        let mut spare = 1_000_000;
        for node in body.nodes().filter(|n| n.kind() == Kind::Table) {
            let mut table = Table {
                name: node
                    .raw_attribute(Ns::Table, "name")
                    .map_or_else(String::new, |name| name.into_owned()),
                rows: Vec::new(),
            };
            // Column, width and last row of the cells that reach further down.
            let mut tall = Vec::<(usize, usize, usize)>::new();
            for (row, node) in node
                .children()
                .filter(|r| r.kind() == Kind::Row)
                .enumerate()
            {
                tall.retain(|&(_, _, last)| last >= row);
                let mut cells = Vec::new();
                let mut skip = 0;
                for (stored, cell) in node
                    .children()
                    .filter(|c| matches!(c.kind(), Kind::Cell | Kind::CoveredCell))
                    .flat_map(|cell| std::iter::repeat_n(cell, copies(cell, &mut spare)))
                    .enumerate()
                {
                    let covered = cell.kind() == Kind::CoveredCell;
                    // Writer joins cells side by side and does not count the
                    // covered ones, but it counts those below a tall cell.
                    if covered && skip != 0 {
                        skip -= 1;
                        continue;
                    }
                    let height = span(cell, "number-rows-spanned");
                    let width = if covered {
                        tall.iter()
                            .find(|(col, _, _)| *col == stored)
                            .map_or(1, |(_, width, _)| *width)
                    } else {
                        let width = span(cell, "number-columns-spanned");
                        if height > 1 {
                            tall.push((stored, width, row.saturating_add(height - 1)));
                        }
                        width
                    };
                    skip = width - 1;
                    let at = Address {
                        table: grid.tables.len(),
                        row,
                        col: stored,
                    };
                    let last = Address {
                        row: row.saturating_add(height - 1),
                        col: stored.saturating_add(width - 1),
                        ..at
                    };
                    grid.cells.push((Area { first: at, last }, cell.id()));
                    let place = &mut grid.places[cell.id().0 as usize];
                    if *place == 0 {
                        *place = grid.cells.len() as u32;
                    }
                    cells.push(cell.id());
                }
                table.rows.push(cells);
            }
            grid.tables.push(table);
        }
        grid
    }

    pub(super) fn of(body: Body<'_>) -> &Grid {
        body.tree()
            .writer_grid
            .get_or_init(|| Box::new(Self::build(body)))
    }
    pub(super) fn address(&self, id: NodeId) -> Option<Area> {
        self.place(id).map(|place| self.cells[place].0)
    }
    /// The addresses of all copies of a cell.
    pub(super) fn addresses(&self, id: NodeId) -> impl Iterator<Item = Area> {
        let from = self.place(id).unwrap_or(self.cells.len());
        let copies = self.cells[from..].iter();
        copies.take_while(move |c| c.1 == id).map(|c| c.0)
    }
    fn place(&self, id: NodeId) -> Option<usize> {
        (*self.places.get(id.0 as usize)? as usize).checked_sub(1)
    }
    fn cell(&self, at: Address) -> Option<NodeId> {
        self.tables
            .get(at.table)?
            .rows
            .get(at.row)?
            .get(at.col)
            .copied()
    }

    fn point(&self, table: usize, s: &str) -> Option<Address> {
        let (table, local) = if let Some((name, local)) = s.rsplit_once('.') {
            let mut named = (0..self.tables.len()).filter(|&i| self.tables[i].name == name);
            let table = named.next()?;
            if name.is_empty() || named.next().is_some() {
                return None;
            }
            (table, local)
        } else {
            (table, s)
        };
        let n = local.bytes().take_while(u8::is_ascii_alphabetic).count();
        let (col, row) = local.split_at(n);
        if col.is_empty() || row.starts_with('0') || !row.bytes().all(|c| c.is_ascii_digit()) {
            return None;
        }
        let col = col.bytes().try_fold(0usize, |a, b| {
            // Writer uses A..Z, a..z, AA..AZ, Aa..Az.
            let digit = if b.is_ascii_uppercase() {
                b - b'A' + 1
            } else {
                b - b'a' + 27
            };
            a.checked_mul(52)?.checked_add(usize::from(digit))
        })?;
        Some(Address {
            table,
            row: row.parse::<usize>().ok()?.checked_sub(1)?,
            col: col - 1,
        })
    }
    fn points(&self, table: usize, text: &str) -> Option<[Address; 2]> {
        let (from, to) = text
            .split_once(':')
            .map_or((text, None), |(a, b)| (a, Some(b)));
        let first = self.point(table, from)?;
        let last = if let Some(to) = to {
            self.point(first.table, to)?
        } else {
            first
        };
        if first.table != last.table {
            return None;
        }
        Some([first, last])
    }

    fn table_cells(&self, table: usize) -> &[(Area, NodeId)] {
        let from = self.cells.partition_point(|(at, _)| at.first.table < table);
        let to = self
            .cells
            .partition_point(|(at, _)| at.first.table <= table);
        &self.cells[from..to]
    }

    /// The place in `cells` of an address. Repeated cells have one per copy.
    fn slot(&self, at: Address) -> Option<usize> {
        let row = self.tables.get(at.table)?.rows.get(at.row)?;
        (at.col < row.len()).then_some(self.place(row[0])? + at.col)
    }

    // Resolve the two Writer names before ordering the physical corners.
    // B1 can occupy the same column as C2 in a row with a horizontal merge.
    fn bounds(&self, [a, b]: [Address; 2]) -> Option<Area> {
        let one = self.cells[self.slot(a)?].0;
        if a == b {
            return Some(one);
        }
        let (a, b) = (one, self.cells[self.slot(b)?].0);
        let table = a.first.table;
        let mut first = Address {
            table,
            row: a.first.row.min(b.first.row),
            col: a.first.col.min(b.first.col),
        };
        let last = Address {
            table,
            row: a.last.row.max(b.last.row),
            col: a.last.col.max(b.last.col),
        };
        // Writer starts at a complete cell in the top row.
        let start = self.slot(Address { col: 0, ..first })?;
        let row = &self.cells[start..start + self.tables[table].rows[first.row].len()];
        let pos = row.partition_point(|(cell, _)| cell.first.col < first.col);
        first.col = row.get(pos)?.0.first.col;
        Some(Area { first, last })
    }

    pub(super) fn area(&self, table: usize, text: &str) -> Option<Area> {
        self.bounds(self.points(table, text)?)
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
            let points = grid.points(at.first.table, raw)?;
            if grid.bounds(points)?.contains(at) {
                return None;
            }
            for p in points {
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
    /// The level of each entry of `cells`, or zero.
    fn levels(&self, body: Body<'_>) -> Vec<u32> {
        let formula = |place: usize| {
            body.node(self.cells[place].1)
                .filter(|n| n.start_tag().contains(":formula") && n.has_cell_formula())
        };
        let formulas: Vec<usize> = (0..self.cells.len())
            .filter(|&place| formula(place).is_some())
            .collect();
        let mut levels = vec![0; self.cells.len()];
        let mut readers = vec![Vec::<usize>::new(); formulas.len()];
        let mut counts = vec![0usize; formulas.len()];
        let mut ready = Vec::new();
        let mut budget = 1_000_000_usize;
        for (index, &place) in formulas.iter().enumerate() {
            let Some(expr) = formula(place).and_then(Node::cell_formula) else {
                counts[index] = 1;
                continue;
            };
            let table = self.cells[place].0.first.table;
            for reference in expr.split('<').skip(1).filter_map(|s| s.split_once('>')) {
                let Some(area) = self.area(table, reference.0) else {
                    continue;
                };
                let from = formulas.partition_point(|&p| self.cells[p].0.first < area.first);
                for (input, &place) in formulas.iter().enumerate().skip(from) {
                    let at = self.cells[place].0;
                    if at.first > area.last {
                        break;
                    }
                    if budget == 0 {
                        return Vec::new();
                    }
                    budget -= 1;
                    if area.contains(at) {
                        readers[input].push(index);
                        counts[index] += 1;
                    }
                }
            }
            if counts[index] == 0 {
                ready.push(index);
            }
        }
        let mut depth = 1;
        while !ready.is_empty() {
            for index in std::mem::take(&mut ready) {
                levels[formulas[index]] = depth;
                for reader in std::mem::take(&mut readers[index]) {
                    counts[reader] -= 1;
                    if counts[reader] == 0 {
                        ready.push(reader);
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
            .get(grid.place(self.id())?)
            .copied()
            .filter(|level| *level != 0)
            .map(|level| level as usize)
    }
}

/// The place of a table cell among all cells of the document.
#[doc(hidden)]
#[derive(Clone, Copy, Debug)]
pub struct CellPlace(Area);

/// The places that a Writer formula reads.
#[doc(hidden)]
#[derive(Clone, Debug, Default)]
pub struct FormulaReads {
    areas: Vec<Area>,
    tables: Vec<NodeId>,
}

impl FormulaReads {
    /// Whether the formula reads the cell at `place`.
    #[must_use]
    pub fn contains(&self, place: CellPlace) -> bool {
        self.areas.iter().any(|area| area.contains(place.0))
    }

    /// The first cell of each other table that the formula names.
    #[must_use]
    pub fn tables(&self) -> &[NodeId] {
        &self.tables
    }
}

impl Node<'_> {
    /// The place that a formula can name for this cell.
    #[doc(hidden)]
    #[must_use]
    pub fn cell_place(self) -> Option<CellPlace> {
        Grid::of(self.body()).address(self.id()).map(CellPlace)
    }

    /// The places that `expression` reads when it stands in this cell.
    #[doc(hidden)]
    #[must_use]
    pub fn formula_reads(self, expression: &str) -> FormulaReads {
        let grid = Grid::of(self.body());
        let Some(at) = grid.address(self.id()) else {
            return FormulaReads::default();
        };
        let references = expression.split('<').skip(1);
        let areas: Vec<_> = references
            .filter_map(|s| grid.area(at.first.table, s.split_once('>')?.0))
            .collect();
        let mut tables: Vec<_> = areas.iter().map(|area| area.first.table).collect();
        tables.sort_unstable();
        tables.dedup();
        let tables = tables.into_iter().filter(|table| *table != at.first.table);
        let tables = tables.filter_map(|table| {
            grid.cell(Address {
                table,
                row: 0,
                col: 0,
            })
        });
        FormulaReads {
            tables: tables.collect(),
            areas,
        }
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
        let mut stack = vec![(target.first.table, std::borrow::Cow::Borrowed(expression))];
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
                let from = grid.cells.partition_point(|(at, _)| at.first < area.first);
                for &(at, id) in &grid.cells[from..] {
                    if at.first > area.last {
                        break;
                    }
                    if left == 0 {
                        return Err(refused(
                            "simplify the reference chain to check the Writer formula",
                        ));
                    }
                    left -= 1;
                    if !area.contains(at) || !seen.insert(id) {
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
        Ok(())
    }
}
