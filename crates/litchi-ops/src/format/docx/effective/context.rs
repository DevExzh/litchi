//! A run carries its address but no parents. Cache the most recent table,
//! row, cell and paragraph so that querying successive runs does not scan
//! the preceding rows, cells or runs again.
use super::super::{
    Kind, Node, element::path_with, nested::parent_node, node::Step, structure::resolve_path,
};
use litchi_core::{Position, selector::Path};
use litchi_docx::{Blocks, Row, properties, styles::catalog::effective::Cell};
use std::sync::{Arc, Mutex};

struct Table {
    path: Vec<Step>,
    properties: Arc<properties::Table>,
    rows: Vec<Row>,
    row: Option<RowCells>,
}

struct RowCells {
    index: usize,
    cells: Vec<(usize, litchi_docx::Cell)>,
    columns: usize,
    blocks: Option<(usize, Blocks)>,
}

impl RowCells {
    fn read(row: &Row, index: usize) -> Option<Self> {
        let properties = row.properties().ok()?;
        let mut columns = properties.grid_before.unwrap_or_default() as usize;
        let mut cells = Vec::new();
        for cell in row.cells().ok()? {
            let column = columns;
            columns = columns.saturating_add(cell.grid_span().unwrap_or(1));
            cells.push((column, cell));
        }
        columns = columns.saturating_add(properties.grid_after.unwrap_or_default() as usize);
        Some(Self {
            index,
            cells,
            columns,
            blocks: None,
        })
    }
}

#[derive(Default)]
pub(super) struct Cache(Mutex<Option<Box<State>>>);

#[derive(Default)]
struct State {
    table: Option<Table>,
    paragraph: Option<(Vec<Step>, Arc<properties::Paragraph>)>,
}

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
}

impl State {
    fn table(&mut self, node: &Node<'_>, at: usize) -> Option<&mut Table> {
        let path = &node.address.steps()[..=at];
        if self.table.as_ref().is_none_or(|t| t.path != path) {
            let address = path_with(node, None);
            let prefix = Path::from_steps(address.steps()[..=at].to_vec());
            let table = resolve_path(node.docx, &prefix.into())
                .ok()?
                .table()
                .ok()??;
            self.table = Some(Table {
                properties: Arc::new(table.properties().ok()?),
                rows: table.rows().ok()?.into_vec(),
                path: path.to_vec(),
                row: None,
            });
        }
        self.table.as_mut()
    }

    fn position(
        &mut self,
        node: &Node<'_>,
        para: &[Step],
        ctx: &mut Context,
    ) -> Option<litchi_docx::Paragraph> {
        let at = para.iter().rposition(|s| s.kind == Kind::Table)?;
        let [r, c, rest @ ..] = &para[at + 1..] else {
            return None;
        };
        let (r, c) = (r.ordinal as usize, c.ordinal as usize);
        let table = self.table(node, at)?;
        if table.row.as_ref().is_none_or(|row| row.index != r) {
            table.row = RowCells::read(table.rows.get(r)?, r);
        }
        let row = table.row.as_mut()?;
        let (col, cell) = row.cells.get(c)?;
        ctx.row = (r, table.rows.len());
        ctx.column = (
            *col,
            table.properties.grid.as_ref().map_or(row.columns, Vec::len),
        );
        ctx.table = Some(Arc::clone(&table.properties));
        let [p] = rest else { return None };
        if node.kind != Kind::Run || ctx.paragraph.is_some() {
            return None;
        }
        if row.blocks.as_ref().is_none_or(|(n, _)| *n != c) {
            row.blocks = Some((c, cell.blocks().ok()?));
        }
        row.blocks
            .as_ref()?
            .1
            .paragraph(Position::new(p.ordinal as usize))
    }
}

impl Cache {
    pub(super) fn read(&self, node: &Node<'_>) -> Context {
        let mut ctx = Context::default();
        let path = node.address.steps();
        let run = node.kind == Kind::Run;
        let para = &path[..path.len() - usize::from(run)];
        if !run && !para.iter().any(|s| s.kind == Kind::Table) {
            return ctx;
        }
        // A concurrent query can use its own state. Never hold the cache
        // lock while reading a part or traversing table contents.
        let slot = || {
            self.0
                .lock()
                .unwrap_or_else(std::sync::PoisonError::into_inner)
        };
        let mut state = slot().take().unwrap_or_default();
        if run && let Some((_, p)) = state.paragraph.as_ref().filter(|(s, _)| s == para) {
            ctx.paragraph = Some(p.clone());
        }
        let p = state.position(node, para, &mut ctx);
        if run
            && ctx.paragraph.is_none()
            && let Some(p) = p.or_else(|| {
                parent_node(node.docx, node)
                    .ok()?
                    .as_paragraph()
                    .ok()?
                    .cloned()
            })
            && let Ok(p) = p.direct_properties()
        {
            let p = Arc::new(p);
            state.paragraph = Some((para.to_vec(), p.clone()));
            ctx.paragraph = Some(p);
        }
        *slot() = Some(state);
        ctx
    }
}
