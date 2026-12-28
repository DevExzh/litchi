//! Add shading by table after all required commands have been selected.
use super::{Out, history, warn};
use crate::format::docx::setters::character;
use crate::transaction::SemanticLimits;
use crate::{Key, Props};
use litchi_docx::properties::Shading as Value;

#[derive(Default)]
pub(super) struct Shading {
    tables: Vec<Table>,
    buffered: usize,
}

#[derive(Default)]
struct Table {
    index: usize,
    cells: Vec<(String, Value)>,
    omitted: bool,
}

impl Shading {
    // Save the small typed value as the layout reader visits the cell. No
    // second scan of the table is needed just to recover its colors.
    pub(super) fn note(&mut self, index: usize, path: &str, value: Value) {
        if self.tables.last().is_none_or(|t| t.index != index) {
            self.tables.push(Table {
                index,
                ..Table::default()
            });
        }
        let Some(table) = self.tables.last_mut() else {
            return;
        };
        if table.omitted {
            return;
        }
        // Even an empty table reserves CELL_BYTES per cell in the replay
        // estimate. Each standalone set keeps that table twice.
        let limits = SemanticLimits::default();
        let count = table.cells.len() + 1;
        if self.buffered == limits.max_operations()
            || count * count * (2 * history::CELL_BYTES) > limits.max_snapshot_bytes()
        {
            self.buffered -= table.cells.len();
            table.cells = Vec::new();
            table.omitted = true;
            return;
        }
        table.cells.push((path.to_owned(), value));
        self.buffered += 1;
    }

    pub(super) fn emit(self, out: &mut Out) {
        if self.tables.is_empty() {
            return;
        }
        let mut fits = history::room_for_tables(out);
        for table in self.tables {
            let start = out.items.len();
            for (path, value) in table.cells {
                let props =
                    Props::new().with(Key::wire("shd"), character::shading(value).to_string());
                out.set(&path, props);
            }
            if table.omitted || !fits(&out.items[start..]) {
                out.items.truncate(start);
                warn(
                    out,
                    format!(
                        "dump skipped cell shading at /body/tbl[{}] to fit the replay limits",
                        table.index
                    ),
                );
            }
        }
    }
}
