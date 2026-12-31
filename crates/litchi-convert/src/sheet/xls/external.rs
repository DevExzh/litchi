//! Rebuild external name definitions and cached sheet data without refreshing them.
use crate::sheet::model::{ExternalBook, Range};
use litchi_sheet::formula::{CellRef, Expr, Reference, SheetScope, Target, text};
use litchi_xls::{CachedValue, ErrorValue, ExternalWorkbook, Name, NameBody};
use litchi_xlsx::external_links::{Cell, CellType, DefinedName, Row, SheetData};
use std::collections::BTreeMap;

pub(super) fn publish<'a>(
    parts: &mut litchi_xlsx::authoring::ObjectParts,
    index: usize,
    directory: &ExternalBook,
    source: &ExternalWorkbook,
    names: impl Iterator<Item = &'a Name>,
) -> Option<()> {
    let mut definitions = Vec::new();
    for name in names {
        let NameBody::ExternalDefinedName {
            sheet_index,
            name,
            formula_bytes,
        } = name.body()
        else {
            return None;
        };
        let refers_to = match formula_bytes.as_slice() {
            // Excel leaves a missing external definition unspecified. The
            // error tokens, in contrast, carry an explicit #REF! value.
            [] => None,
            [0x3a, 0xff, 0xff, 0xff, 0xff, rest @ ..] if rest.len() == 4 => None,
            [0x3b, 0xff, 0xff, 0xff, 0xff, rest @ ..] if rest.len() == 8 => None,
            _ => Some(definition(formula_bytes, directory)?),
        };
        definitions.push(DefinedName {
            name: name.clone(),
            sheet_id: sheet_index.map(u32::from),
            refers_to,
        });
    }
    let mut cached = Vec::new();
    for (sheet_index, sheet) in source.sheets().iter().enumerate() {
        if sheet.cache_rows().is_empty() {
            continue;
        }
        let mut rows = BTreeMap::new();
        for run in sheet.cache_rows() {
            let row = u32::from(run.row());
            let cells = rows.entry(row).or_insert_with(Vec::new);
            for (offset, value) in run.values().iter().enumerate() {
                let column = u32::from(run.first_column()) + offset as u32;
                let (cell_type, raw_value) = match value {
                    CachedValue::Blank => continue,
                    CachedValue::Number(v) => (CellType::Number, v.to_string()),
                    CachedValue::Boolean(v) => (CellType::Boolean, u8::from(*v).to_string()),
                    CachedValue::Text(v) => (CellType::String, v.clone()),
                    CachedValue::Error(error) => (
                        CellType::Error,
                        match error {
                            ErrorValue::Null => "#NULL!",
                            ErrorValue::DivisionByZero => "#DIV/0!",
                            ErrorValue::Value => "#VALUE!",
                            ErrorValue::Reference => "#REF!",
                            ErrorValue::Name => "#NAME?",
                            ErrorValue::Number => "#NUM!",
                            ErrorValue::NotAvailable => "#N/A",
                            ErrorValue::GettingData => "#GETTING_DATA",
                        }
                        .to_owned(),
                    ),
                };
                cells.push(Cell {
                    reference: Some(Range::cell(row, column).text()),
                    cell_type,
                    raw_value: Some(raw_value),
                    value_metadata_index: 0,
                });
            }
        }
        cached.push(SheetData {
            sheet_id: sheet_index as u32,
            refresh_error: !sheet.cache_valid(),
            rows: rows
                .into_iter()
                .map(|(row, cells)| Row {
                    row: row + 1,
                    cells,
                })
                .collect(),
        });
    }
    if !definitions.is_empty() || !cached.is_empty() {
        parts
            .set_external_link_data(index, directory, definitions, cached)
            .ok()?;
    }
    Some(())
}

fn definition(data: &[u8], book: &ExternalBook) -> Option<String> {
    let word = |at: usize| u16::from_le_bytes([data[at], data[at + 1]]);
    let cell = |row, col| {
        let col = word(col);
        if col > 255 {
            return None;
        }
        Some(CellRef::new(
            u32::from(word(row)),
            u32::from(col),
            true,
            true,
        ))
    };
    let target = match data {
        [0x1c, 0x17] => return Some("#REF!".into()),
        [0x3c, ..] if data.len() == 9 => return Some("#REF!".into()),
        [0x3d, ..] if data.len() == 13 => return Some("#REF!".into()),
        [0x3a, ..] if data.len() == 9 => Target::Cell(cell(5, 7)?),
        [0x3b, ..] if data.len() == 13 => Target::Area(cell(5, 9)?, cell(7, 11)?),
        _ => return None,
    };
    if word(1) != word(3) {
        return None;
    }
    let scope = SheetScope::Sheet(book.sheets.get(usize::from(word(1)))?.clone());
    Some(text::print(&Expr::Reference(Reference { scope, target })))
}
