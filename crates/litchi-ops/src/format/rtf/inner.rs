//! Paths longer than the inline body table address, allocated only on
//! the first visit to an inner table. Child indices refer to this snapshot.
use super::{Kind, Node, Rtf, node::Item};
use crate::node::PathStep;
use litchi_core::Position;
use litchi_rtf::{Cell, Row, Table, TableCellCoordinate, TableCellPath};
use std::sync::{Arc, OnceLock};

#[derive(Clone, Copy)]
pub(crate) enum Inner<'f> {
    Table(&'f Table<'f>),
    Row(&'f Row<'f>),
    Cell(&'f Row<'f>, usize),
}

struct Entry {
    parent: Option<usize>,
    root: [usize; 3],
    index: usize,
    kind: Kind,
    children: usize,
    path: OnceLock<Vec<PathStep<'static>>>,
}

#[derive(Default)]
pub(super) struct Index {
    roots: Vec<([usize; 3], usize)>,
    entries: Vec<Entry>,
}

impl Index {
    fn new(doc: &Rtf) -> Self {
        let mut result = Self::default();
        for (t, table) in doc.package().tables().iter().enumerate() {
            for (r, row) in table.rows().iter().enumerate() {
                for (c, cell) in row.cells().iter().enumerate() {
                    if !cell.nested_tables().is_empty() {
                        result.roots.push(([t, r, c], result.entries.len()));
                        result.add([t, r, c], None, Inner::Cell(row, c));
                    }
                }
            }
        }
        result
    }

    fn add(&mut self, root: [usize; 3], parent: Option<usize>, value: Inner<'_>) {
        let start = self.entries.len();
        for i in 0..value.count() {
            self.entries.push(Entry {
                root,
                parent,
                index: i,
                kind: value.child_kind(),
                children: 0,
                path: OnceLock::new(),
            });
        }
        for i in 0..value.count() {
            self.entries[start + i].children = self.entries.len();
            self.add(root, Some(start + i), value.child(i));
        }
    }

    pub(super) fn path(&self, id: usize) -> &[PathStep<'static>] {
        let e = &self.entries[id];
        e.path.get_or_init(|| {
            let step = |name, i| PathStep::at(name, Position::new(i));
            let [t, r, c] = e.root;
            let mut p = match e.parent {
                Some(i) => self.path(i).to_vec(),
                None => vec![
                    PathStep::new("body"),
                    step("tbl", t),
                    step("tr", r),
                    step("tc", c),
                ],
            };
            p.push(step(super::node::kind_step(e.kind), e.index));
            p
        })
    }

    pub(super) fn target(&self, mut id: usize) -> TableCellPath {
        let [t, r, c] = self.entries[id].root;
        let mut path = TableCellPath::outer(t, r, c);
        loop {
            let cell = &self.entries[id];
            let row = &self.entries[cell.parent.expect("inner cell has a row")];
            let table = &self.entries[row.parent.expect("inner row has a table")];
            path.nested.push(TableCellCoordinate {
                table_index: table.index,
                row_index: row.index,
                cell_index: cell.index,
            });
            let Some(next) = table.parent else { break };
            id = next;
        }
        path.nested.reverse();
        path
    }
}

impl Rtf {
    pub(super) fn inner(&self) -> &Index {
        self.0
            .inner_tables
            .get_or_init(|| Arc::new(Index::new(self)))
    }
    pub(super) fn nested_text(&self, id: usize) -> &str {
        self.nested_cell(id).text()
    }
    pub(super) fn nested_cell(&self, id: usize) -> &Cell<'_> {
        let path = self.inner().target(id);
        let root = path.root;
        let mut cell = &self.package().tables()[root.table_index].rows()[root.row_index].cells()
            [root.cell_index];
        for c in path.nested {
            cell = &cell.nested_tables()[c.table_index].table.rows()[c.row_index].cells()
                [c.cell_index];
        }
        cell
    }
}

impl<'f> Inner<'f> {
    pub(super) fn child_kind(self) -> Kind {
        match self {
            Self::Cell(..) => Kind::Table,
            Self::Table(_) => Kind::Row,
            Self::Row(_) => Kind::Cell,
        }
    }
    pub(super) fn count(self) -> usize {
        match self {
            Self::Cell(row, c) => row.cells()[c].nested_tables().len(),
            Self::Table(t) => t.row_count(),
            Self::Row(r) => r.cell_count(),
        }
    }
    fn child(self, i: usize) -> Self {
        match self {
            Self::Cell(row, c) => Self::Table(&row.cells()[c].nested_tables()[i].table),
            Self::Table(t) => Self::Row(&t.rows()[i]),
            Self::Row(r) => Self::Cell(r, i),
        }
    }
}

impl<'f> Node<'f> {
    pub(super) fn inner_child(&self, kind: Kind, i: usize) -> Option<Self> {
        let (element, key) = match self.item {
            Item::Cell {
                table,
                row,
                cell,
                parent,
                ..
            } => (Inner::Cell(parent, cell), Some([table, row, cell])),
            Item::Nested(value, _) => (value, None),
            _ => return None,
        };
        if element.child_kind() != kind || element.count() <= i {
            return None;
        }
        let index = self.doc.inner();
        let start = if let Some(key) = key {
            let pos = index.roots.binary_search_by_key(&key, |x| x.0).ok()?;
            index.roots[pos].1
        } else if let Item::Nested(_, id) = self.item {
            index.entries[id].children
        } else {
            return None;
        };
        Some(self.child(
            kind,
            Item::Nested(element.child(i), start + i),
            Position::new(i),
        ))
    }
}
