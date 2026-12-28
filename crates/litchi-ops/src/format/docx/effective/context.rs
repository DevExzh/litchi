//! Keep the current ancestry during a depth-first query. A sibling reuses
//! all of its parent's indexes, including enclosing controls and tables.
use super::super::{Docx, Kind, Node, nav, node::Step, parts, shape};
use litchi_core::Position;
use litchi_docx::{Blocks, Row, properties, styles::catalog::effective::Cell};
use std::sync::{Arc, Mutex};

enum Layer {
    Notes,
    Blocks(Blocks),
    Table(Arc<properties::Table>, Vec<Row>, usize),
    Row(Vec<litchi_docx::Cell>),
    Paragraph(Arc<properties::Paragraph>),
}

impl Layer {
    fn open(docx: &Docx, parent: Option<&Self>, step: Step) -> Option<Self> {
        let i = step.ordinal as usize;
        let pos = Position::new(i);
        Some(match (parent, step.kind) {
            (_, Kind::Body) => Self::Blocks(nav::load_body(docx).ok()?),
            (_, Kind::Footnotes | Kind::Endnotes) => Self::Notes,
            (_, Kind::Header | Kind::Footer | Kind::Footnote | Kind::Endnote) => {
                let (_, story) = parts::story_of(docx, step.kind, i).ok()?;
                Self::Blocks(parts::story_blocks(docx, story).ok()??)
            },
            (_, Kind::TextBox) => {
                Self::Blocks(shape::text_box(docx, i).ok()?.blocks().ok()??.clone())
            },
            (Some(Self::Blocks(blocks)), Kind::Sdt) => {
                Self::Blocks(blocks.content_control(pos)?.blocks().ok()?)
            },
            (Some(Self::Blocks(blocks)), Kind::Table) => {
                let table = blocks.table(pos)?;
                let rows = table.rows().ok()?.into_vec();
                let headers = rows
                    .iter()
                    .take_while(|row| row.properties().is_ok_and(|r| r.header == Some(true)))
                    .count();
                Self::Table(Arc::new(table.properties().ok()?), rows, headers)
            },
            (Some(Self::Table(_, rows, _)), Kind::Row) => {
                Self::Row(rows.get(i)?.cells().ok()?.into_vec())
            },
            (Some(Self::Row(cells)), Kind::Cell) => Self::Blocks(cells.get(i)?.blocks().ok()?),
            (Some(Self::Blocks(blocks)), Kind::Paragraph) => {
                Self::Paragraph(Arc::new(blocks.paragraph(pos)?.direct_properties().ok()?))
            },
            _ => return None,
        })
    }
}

#[derive(Default)]
pub(super) struct Cache(Mutex<Vec<(Step, Layer)>>);

#[derive(Default)]
pub(super) struct Context {
    pub(super) paragraph: Option<Arc<properties::Paragraph>>,
    table: Option<Arc<properties::Table>>,
    row: (usize, usize),
    column: (usize, usize),
}

impl Context {
    pub(super) fn cell(&self) -> Option<Cell<'_>> {
        Some(Cell {
            table: self.table.as_deref()?,
            row: self.row,
            column: self.column,
        })
    }

    fn read(docx: &Docx, path: &[Step], stack: &mut Vec<(Step, Layer)>) -> Option<Self> {
        let shared = stack
            .iter()
            .zip(path)
            .take_while(|((prev, _), step)| prev == *step)
            .count();
        stack.truncate(shared);
        for &step in &path[shared..] {
            let layer = Layer::open(docx, stack.last().map(|(_, l)| l), step)?;
            stack.push((step, layer));
        }
        let mut ctx = Self::default();
        if let Some((_, Layer::Paragraph(p))) = stack.last() {
            ctx.paragraph = Some(Arc::clone(p));
        }
        if let Some(at) = path.iter().rposition(|s| s.kind == Kind::Table) {
            let [
                (_, Layer::Table(props, rows, headers)),
                (row, Layer::Row(cells)),
                (cell, _),
                ..,
            ] = &stack[at..]
            else {
                return None;
            };
            ctx.table = Some(Arc::clone(props));
            // Word treats the leading repeated headers as a group. With
            // firstRow enabled it occupies one position before the bands.
            let n = row.ordinal as usize;
            let extra = headers.saturating_sub(1);
            ctx.row = if props
                .look
                .as_ref()
                .is_none_or(|look| look.mask() & 0x20 != 0)
            {
                (n.saturating_sub(extra), rows.len() - extra)
            } else {
                (n.max(extra), rows.len())
            };
            // Word counts actual cells for both the edge flags and the bands.
            ctx.column = (cell.ordinal as usize, cells.len());
        }
        Some(ctx)
    }
}

impl Cache {
    pub(super) fn read(&self, node: &Node<'_>) -> Option<Context> {
        let (_, path) = node.address.steps().split_last()?;
        if node.kind != Kind::Run && !path.iter().any(|s| s.kind == Kind::Table) {
            return Some(Context::default());
        }
        // A concurrent query can use its own state. Never hold the cache
        // lock while reading a part or traversing table contents.
        let slot = || {
            self.0
                .lock()
                .unwrap_or_else(std::sync::PoisonError::into_inner)
        };
        let mut stack = std::mem::take(&mut *slot());
        let context = Context::read(node.docx, path, &mut stack);
        *slot() = stack;
        context
    }
}
