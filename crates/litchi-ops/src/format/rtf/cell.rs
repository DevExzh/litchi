//! Cell paragraphs and runs borrow their native text. Only callers asking
//! for a long NodePath need the backing array of steps.

use super::{Kind, Node, Rtf, node::Item};
use crate::node::{NodePath, PathStep};
use crate::{Code, Error, Result};
use litchi_core::Position;
use std::sync::{Arc, OnceLock};

pub(super) fn columns(table: &litchi_rtf::Table<'_>) -> usize {
    table
        .rows()
        .iter()
        .map(litchi_rtf::Row::cell_count)
        .max()
        .unwrap_or_default()
}

type Address = [PathStep<'static>; 6];
type Slots = Vec<OnceLock<Box<Address>>>;

#[derive(Default)]
struct CellPaths {
    first: OnceLock<Box<Address>>,
    others: OnceLock<Vec<Slots>>,
}

pub(super) struct Paths {
    rows: Vec<Vec<usize>>,
    cells: Vec<CellPaths>,
}

impl Paths {
    fn new(doc: &Rtf) -> Self {
        let mut count = 0;
        let rows = doc
            .package()
            .tables()
            .iter()
            .map(|table| {
                table
                    .rows()
                    .iter()
                    .map(|row| {
                        let start = count;
                        count += row.cell_count();
                        start
                    })
                    .collect()
            })
            .collect();
        let mut cells = Vec::new();
        cells.resize_with(count, CellPaths::default);
        Self { rows, cells }
    }
}

impl<'f> Node<'f> {
    pub(super) fn cell_path(&self, p: usize, run: Option<usize>) -> NodePath<'f> {
        let [_, t, r, c] = self.steps.positions;
        let paths = self
            .doc
            .0
            .cell_paths
            .get_or_init(|| Arc::new(Paths::new(self.doc)));
        let cell = &paths.cells[paths.rows[t][r] + c];
        let i = run.unwrap_or_default();
        let slot = if (p, i) == (0, 0) {
            &cell.first
        } else {
            let others = cell.others.get_or_init(|| {
                let package = self.doc.package();
                (0..package.tables()[t].rows()[r].cells()[c].paragraphs().len())
                    .map(|j| {
                        let count = package
                            .cell_paragraph(t, r, c, j)
                            .map_or(0, |para| para.run_count());
                        let mut slots = Vec::new();
                        slots.resize_with(count.max(1), OnceLock::new);
                        slots
                    })
                    .collect()
            });
            &others[p][i]
        };
        let steps = slot.get_or_init(|| Box::new(self.cell_steps(p, i)));
        NodePath::new(&steps[..if run.is_some() { 6 } else { 5 }])
    }

    fn cell_steps(&self, p: usize, i: usize) -> Address {
        let [_, t, r, c] = self.steps.positions;
        let at = |name, index| PathStep::at(name, Position::new(index));
        [
            PathStep::new("body"),
            at("tbl", t),
            at("tr", r),
            at("tc", c),
            at("p", p),
            at("r", i),
        ]
    }

    /// A serializer consumes the address immediately, so it can borrow
    /// a local array instead of keeping the steps for the document's life.
    pub(crate) fn write_path(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        use std::fmt::Display;
        match self.item {
            Item::CellParagraph(_, p) => NodePath::new(&self.cell_steps(p, 0)[..5]).fmt(f),
            Item::CellRun(_, p, i) => NodePath::new(&self.cell_steps(p, i)).fmt(f),
            _ => self.path().fmt(f),
        }
    }

    pub(super) fn cell_text_count(&self) -> Option<usize> {
        match self.item {
            Item::Cell { value, .. } => Some(value.paragraphs().len()),
            Item::CellParagraph(p, _) => Some(p.run_count()),
            _ => None,
        }
    }

    pub(super) fn cell_child(&self, index: usize) -> Result<Self> {
        let missing = || {
            Error::new(
                Code::UnsupportedCapability,
                "the RTF cell's paragraph or run has no retained text range",
            )
        };
        let (kind, item) = match self.item {
            Item::Cell {
                table, row, cell, ..
            } => {
                let p = self
                    .doc
                    .package()
                    .cell_paragraph(table, row, cell, index)
                    .ok_or_else(missing)?;
                (Kind::Paragraph, Item::CellParagraph(p, index))
            },
            Item::CellParagraph(p, i) => {
                let run = p.run(index).ok_or_else(missing)?;
                (Kind::Run, Item::CellRun(run, i, index))
            },
            _ => return Err(missing()),
        };
        Ok(Self {
            kind,
            item,
            ..*self
        })
    }
}

impl Node<'_> {
    /// Compare the inputs of the table and paragraph format maps.
    pub(crate) fn same_table_format(&self, other: &Node<'_>) -> bool {
        if !std::ptr::eq(self.doc, other.doc) {
            return false;
        }
        match (self.item, other.item) {
            (Item::CellParagraph(a, _), Item::CellParagraph(b, _)) => a.same_format(b),
            (
                Item::Cell {
                    value: a,
                    parent: x,
                    cell: i,
                    ..
                },
                Item::Cell {
                    value: b,
                    parent: y,
                    cell: j,
                    ..
                },
            ) => {
                a.layout() == b.layout()
                    && a.shading() == b.shading()
                    && a.merge() == b.merge()
                    && a.padding() == b.padding()
                    && super::properties::cell_width(x, i) == super::properties::cell_width(y, j)
            },
            _ => false,
        }
    }
}
