//! Scalar commits have already decoded the changed worksheet. The other
//! sheets need a semantic projection only if they contain formula records.

use super::{Edit, OutdatedResult, Records, Result, kind};
use crate::cell_values::worksheet::Change;
use crate::package::formula::excel_name_eq;
use litchi_core::sheet::{Cell as _, CellValue, WorkbookTrait};
use litchi_sheet::{
    Cell,
    formula::results::{Dependencies, Event},
};

impl crate::Workbook {
    pub(crate) fn invalidate_readers(&mut self, index: usize, changes: &[Change]) -> Result<()> {
        let mut graph = Dependencies::default();
        let mut inputs = false;
        let mut authored = std::collections::HashSet::new();
        let edited = self.catalog_position_for_worksheet(index)?;
        for change in changes {
            let old = change.before();
            let new = change.after();
            if old.and_then(|c| c.formula()) == new.and_then(|c| c.formula())
                && (new.is_some_and(|c| c.formula().is_some())
                    || old.map(|c| c.value()) == new.map(|c| c.value()))
            {
                // A refresh computes the changed formulas together, even
                // when it publishes one worksheet at a time.
                continue;
            }
            let at = change.reference();
            if let Ok(at) = Cell::at(at.row(), at.column()) {
                graph.change((edited, at));
                if new.is_some_and(|c| c.formula().is_some()) {
                    authored.insert((edited, at));
                }
                inputs = true;
            }
        }
        if !inputs {
            return Ok(());
        }
        let column = |name: &str, column: &str| {
            let table = self
                .tables()
                .iter()
                .find(|t| excel_name_eq(t.display_name(), name))?;
            let (_, list) = self
                .structured_tables()
                .iter()
                .find(|(_, t)| t.id == table.table_id())?;
            let offset = table
                .columns()
                .iter()
                .position(|s| excel_name_eq(s, column))?;
            let range = list.range;
            let col = range.first_column + offset as u32;
            Some((
                table.sheet_index(),
                litchi_sheet::Rect::at(range.first_row, col, range.last_row + 1, col + 1).ok()?,
            ))
        };
        let outdated = self.readers(graph, Event::Cells(&column), &[], &authored)?;
        if outdated.is_empty() {
            return Ok(());
        }
        let package = crate::Package::from_workbook(self);
        let mut edit = package.edit_worksheet_settings_with_options(Default::default())?;
        edit.discard(outdated, self)?;
        *self = edit.commit()?.into_package().materialize_workbook()?;
        Ok(())
    }

    fn readers(
        &self,
        mut graph: Dependencies,
        event: Event<'_>,
        hidden: &[(usize, u32)],
        authored: &std::collections::HashSet<(usize, Cell)>,
    ) -> Result<Vec<OutdatedResult>> {
        let mut formulas = Vec::new();
        let names = &self.formula_context.worksheet_names;
        let resolve = |name: &str| names.iter().position(|s| excel_name_eq(s, name));
        for i in 0..self.worksheet_count() {
            {
                let part = self.package.get_part(&self.worksheet_uri(i)?)?;
                if !Records::new(part.blob(), self.raw_limits_value()).any(|r| {
                    r.is_ok_and(|r| {
                        matches!(
                            r.kind(),
                            kind::FMLA_STRING | kind::FMLA_NUM | kind::FMLA_ERROR | kind::FMLA_BOOL
                        )
                    })
                }) {
                    continue;
                }
            }
            let sheet = self.catalog_position_for_worksheet(i)?;
            let ws = self.cached_worksheet(i)?;
            for cell in ws.ordered_cells().filter(|c| c.is_formula()) {
                let Ok(at) = Cell::at(cell.row(), cell.column()) else {
                    continue;
                };
                let key = (sheet, at);
                formulas.push(key);
                if let CellValue::Formula { formula, .. } = cell.value() {
                    event.scan(&mut graph, key, formula, &resolve, hidden);
                } else {
                    graph.change(key);
                }
            }
        }
        if formulas.is_empty() {
            return Ok(Vec::new());
        }
        let affected = graph.affected();
        let mut outdated = Vec::new();
        for key @ (sheet, at) in formulas {
            if affected.contains(&key) && !authored.contains(&key) {
                let cell = (sheet, at.row().get(), at.column().get());
                outdated.push(OutdatedResult {
                    cell,
                    former: cell,
                    is_marked: true,
                });
            }
        }
        Ok(outdated)
    }
}

impl Edit {
    pub(in crate::sheet::settings) fn invalidate_inputs(&mut self) -> Result<()> {
        if self.hidden.is_empty() && !self.date_changed && !self.table_changed {
            return Ok(());
        }
        let candidate = self.preview()?;
        let book = candidate.workbook()?;
        let event = if self.date_changed {
            Event::DateSystem
        } else {
            Event::Values
        };
        self.hidden.sort_unstable();
        let affected = book.readers(
            Dependencies::default(),
            event,
            &self.hidden,
            &Default::default(),
        )?;
        if !affected.is_empty() {
            self.discard(affected, book)?;
        }
        Ok(())
    }

    fn discard(&mut self, outdated: Vec<OutdatedResult>, book: &crate::Workbook) -> Result<()> {
        let calc = book
            .calc()
            .clone()
            .with_opt(crate::calc::Opts::FULL_ON_LOAD, true)?;
        self.outdated = outdated;
        self.write_results(None)?;
        self.set_workbook_settings(None, Some(&calc))?;
        Ok(())
    }
}
