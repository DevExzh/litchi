//! The property projection of one cell, for reads and batch dumps.

use std::borrow::Cow;

use litchi_core::sheet::CellValue;

use super::{CellState, Item, Node, Props, cell_type, display_value, styles};
use crate::error::Result;
use crate::format::xls::Xls;
use crate::format::xls::spec::{CELL_PROPS, CellKey};
use crate::format::xls::style;
use crate::node::{Format, Source, Value};

#[derive(Clone, Copy)]
pub(crate) struct CellProps<'a> {
    file: &'a Xls,
    sheet: usize,
    at: (u32, u32),
    state: CellState<'a>,
    pub(in crate::format::xls) style: Option<style::CellStyle<'a>>,
    dumping: bool,
}

impl<'f> Node<'f> {
    pub(super) fn cell_props(&self, at: (u32, u32)) -> Result<CellProps<'_>> {
        let state = self.cell_state()?;
        let style = match state {
            CellState::Stored(cell) => Some(styles(self.file)?.resolve(cell.xf)),
            CellState::Missing | CellState::Stub => None,
        };
        Ok(CellProps {
            file: self.file,
            sheet: self.sheet,
            at,
            state,
            style,
            dumping: false,
        })
    }

    pub(crate) fn dump_cell(&self) -> Result<CellProps<'_>> {
        self.file.finish(|| {
            let Item::Cell(item) = &self.item else {
                unreachable!("dump visits a cell")
            };
            self.cell_props(item.at())
        })
    }
}

impl<'a> CellProps<'a> {
    pub(crate) fn dump_run_xf(&self) -> Option<u16> {
        let CellState::Stored(cell) = self.state else {
            return None;
        };
        if !self.file.0.has_runs
            || cell.sst == u32::MAX
            || !self.file.owner().is_rich_string(cell.sst)
        {
            return None;
        }
        Some(cell.xf)
    }

    pub(crate) fn dump_runs(&self, cache: &mut super::super::ReplayFonts) -> Option<String> {
        super::super::runs::json(self.file, self.state, Some(cache))
    }

    pub(crate) fn dump_content(&self) -> (Option<String>, Option<String>, Option<&'static str>) {
        let kind = self.get(CellKey::Type).map(|v| v.to_string());
        // A future function on an array belongs to the whole range.
        // Replaying it independently in each member changes the values.
        // Keep the individual caches and the sheet's array warning.
        let formula = self
            .get(CellKey::Formula)
            .map(|v| v.to_string())
            .filter(|formula| {
                !matches!(self.state, CellState::Stored(cell) if cell.array)
                    || !has_future_call(formula)
            });
        let builtin = match self.get(CellKey::NumFmtId) {
            Some(Value::Int(id)) if self.get(CellKey::NumberFormat).is_none() => {
                litchi_sheet::number_format::builtin(id as u32)
            },
            _ => None,
        };
        (kind, formula, builtin)
    }

    pub(crate) fn dump_format(mut self, omitted: &mut bool) -> Format<'a> {
        if !*omitted {
            *omitted = self.style.is_some_and(|s| s.has_extended_properties());
        }
        self.dumping = true;
        Format::new(CELL_PROPS, Source::Xls(Props::Cell(self)))
    }

    pub(in crate::format::xls) fn get(&self, key: CellKey) -> Option<Value<'a>> {
        if self.dumping
            && matches!(
                key,
                CellKey::Runs
                    | CellKey::Merge
                    | CellKey::MergeAnchor
                    | CellKey::Display
                    | CellKey::Tooltip
                    | CellKey::Link
                    | CellKey::Formula
                    | CellKey::Type
                    | CellKey::Evaluated
                    | CellKey::ArrayFormula
                    | CellKey::ArrayRef
                    | CellKey::CachedValue
                    | CellKey::FontName
                    | CellKey::FontSize
                    | CellKey::TextRotation
                    | CellKey::ReadingOrder
                    | CellKey::BorderLeftColor
                    | CellKey::BorderRightColor
                    | CellKey::BorderTopColor
                    | CellKey::BorderBottomColor
                    | CellKey::BorderDiagonalColor
                    | CellKey::BorderDiagonal
                    | CellKey::DiagonalUp
                    | CellKey::DiagonalDown
            )
        {
            return None;
        }
        if matches!(key, CellKey::Merge | CellKey::MergeAnchor) {
            let area = self.file.cell_merge(self.sheet, self.at)?;
            return if key == CellKey::Merge {
                Some(Value::Text(Cow::Owned(
                    crate::format::xls::features::area_label(area),
                )))
            } else {
                (self.at == (area.first_row.into(), area.first_column.into()))
                    .then_some(Value::Bool(true))
            };
        }
        if matches!(key, CellKey::Link | CellKey::Tooltip) {
            return self
                .file
                .cell_link(self.sheet, self.at, key == CellKey::Tooltip);
        }
        if matches!(key, CellKey::Display) {
            let CellState::Stored(cell) = self.state else {
                return None;
            };
            let style = self.style.as_ref()?;
            let styles = style.formatting;
            let code =
                crate::view::sheet::display::xls_code(styles, style.format.map(|f| f.direct()));
            let date_1904 = matches!(styles.date_system(), litchi_xls::DateSystem::Excel1904);
            let value = litchi_sheet::number_format::display(cell.value, code, date_1904);
            return Some(Value::Text(Cow::Owned(value.to_string())));
        }
        let cell = match self.state {
            CellState::Stored(cell) => cell,
            CellState::Stub => {
                return matches!(key, CellKey::Empty).then_some(Value::Bool(true));
            },
            CellState::Missing => return None,
        };
        let value = cell.value;
        match key {
            CellKey::Evaluated => cell
                .formula
                .then_some(Value::Bool(!matches!(value, CellValue::Empty))),
            CellKey::ArrayFormula => cell.array.then_some(Value::Bool(true)),
            CellKey::ArrayRef if cell.array => {
                // The PtgExp fallback has already resolved this owner. Look up only array
                // participants, using the eager worksheet's indexed cell map.
                let sheet = self
                    .file
                    .0
                    .sheet_catalog
                    .get()?
                    .get(self.sheet)?
                    .parsed_worksheet_index()?;
                let ws = self
                    .file
                    .owner()
                    .reader_ref()
                    .ok()?
                    .xls_worksheet(sheet)
                    .ok()?;
                let range = ws.array_formula_at(self.at.0, self.at.1)?.range();
                let pos = |cell: litchi_xls::formula_metadata::Cell| {
                    (u32::from(cell.col()), u32::from(cell.row()))
                };
                let label =
                    crate::format::workbook::Label::range(pos(range.first()), pos(range.last()));
                Some(Value::Text(Cow::Owned(label.as_str().to_owned())))
            },
            CellKey::ArrayRef => None,
            CellKey::Runs => {
                if !self.file.0.has_runs {
                    return None;
                }
                super::super::runs::json(self.file, self.state, None)
                    .map(|s| Value::Text(Cow::Owned(s)))
            },
            CellKey::Type => Some(Value::Token(cell_type(value))),
            CellKey::Formula => match self.state {
                CellState::Stored(cell) => cell
                    .formula_text
                    .map(|text| Value::Text(Cow::Borrowed(text))),
                _ => None,
            },
            CellKey::CachedValue => match self.state {
                CellState::Stored(cell) if cell.formula => {
                    let cached = display_value(value);
                    (!cached.is_empty()).then_some(Value::Text(cached))
                },
                _ => None,
            },
            CellKey::Empty => matches!(value, CellValue::Empty).then_some(Value::Bool(true)),
            key => style::value(self.style.as_ref()?, key),
        }
    }
}

fn has_future_call(formula: &str) -> bool {
    use litchi_sheet::formula::{Expr, Function, functions, text};
    let mut future = false;
    if let Ok(expr) = text::parse(formula) {
        expr.walk(&mut |node| {
            if let Expr::Call(Function::Named(name), _) = node {
                future |= functions::biff12_by_name(name).is_none_or(|(index, ..)| index >= 480);
            }
        });
    }
    future
}
