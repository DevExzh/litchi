//! The notes of cells.

use std::borrow::Cow;
use std::collections::BTreeMap;
use std::fmt::Write as _;

use super::cells::push_run_text;
use crate::shared::odf::xml::push_escaped;
use crate::sheet::model::*;

/// The notes of a sheet by row and column.
pub(super) struct Notes<'a>(BTreeMap<(u32, u32), &'a Comment>);

/// A cell list and its blank runs (see [`SheetStorage::blanks`]).
pub(super) type Grid<'a> = (Cow<'a, Sheet>, Cow<'a, [(usize, u32)]>);

impl<'a> Notes<'a> {
    pub(super) fn new(sheet: &'a Sheet) -> Self {
        Self(
            sheet
                .comments
                .iter()
                .filter(|note| note.row < litchi_sheet::ROWS && note.column < litchi_sheet::COLUMNS)
                .map(|note| ((note.row, note.column), note))
                .collect(),
        )
    }

    pub(super) fn at(&self, cell: &Cell) -> bool {
        !self.0.is_empty() && self.0.contains_key(&(cell.row, cell.column))
    }

    /// The sheet with a stored cell of its own for every note.
    pub(super) fn grid(&self, sheet: &'a Sheet, runs: &'a [(usize, u32)]) -> Grid<'a> {
        let stored = |&(row, column): &(u32, u32)| {
            sheet
                .cells
                .binary_search_by_key(&(row, column), |cell| (cell.row, cell.column))
                .is_ok_and(|at| runs.binary_search_by_key(&at, |run| run.0).is_err())
        };
        if self.0.keys().all(stored) {
            return (Cow::Borrowed(sheet), Cow::Borrowed(runs));
        }
        let mut cells = Vec::with_capacity(sheet.cells.len() + self.0.len());
        let mut blanks = Vec::with_capacity(runs.len() + 1);
        let mut notes = self.0.keys().copied().peekable();
        let mut runs = runs.iter().peekable();
        for (at, cell) in sheet.cells.iter().enumerate() {
            while let Some(note) = notes.next_if(|note| *note < (cell.row, cell.column)) {
                cells.push(blank(sheet, note));
            }
            let Some(&(_, last)) = runs.next_if(|run| run.0 == at) else {
                notes.next_if_eq(&(cell.row, cell.column));
                cells.push(cell.clone());
                continue;
            };
            // Split the run at its notes.
            let mut first = cell.column;
            let mut push = |first: u32, end: u32| {
                if first < end {
                    if first + 1 < end {
                        blanks.push((cells.len(), end - 1));
                    }
                    cells.push(Cell {
                        column: first,
                        ..cell.clone()
                    });
                }
            };
            while let Some((_, column)) = notes.next_if(|note| note.0 == cell.row && note.1 <= last)
            {
                push(first, column);
                push(column, column + 1);
                first = column + 1;
            }
            push(first, last + 1);
        }
        cells.extend(notes.map(|note| blank(sheet, note)));
        let sheet = Sheet {
            name: sheet.name.clone(),
            visibility: sheet.visibility,
            default_row_height: sheet.default_row_height,
            default_column_width: sheet.default_column_width,
            rows: sheet.rows.clone(),
            columns: sheet.columns.clone(),
            merges: sheet.merges.clone(),
            cells,
            ..Sheet::default()
        };
        (Cow::Owned(sheet), Cow::Owned(blanks))
    }

    /// Put the note of a cell into its element, which starts at `start`.
    pub(super) fn write(&self, out: &mut String, start: usize, cell: &Cell, covered: bool) {
        let Some(note) = self.0.get(&(cell.row, cell.column)) else {
            return;
        };
        let mut xml = format!(r#"<office:annotation office:display="{}">"#, note.visible);
        if !note.author.is_empty() {
            xml.push_str("<dc:creator>");
            push_escaped(&mut xml, &note.author);
            xml.push_str("</dc:creator>");
        }
        for line in note.text.replace("\r\n", "\n").split(['\n', '\r']) {
            xml.push_str("<text:p>");
            push_run_text(&mut xml, line);
            xml.push_str("</text:p>");
        }
        xml.push_str("</office:annotation>");
        if out.ends_with("/>") && !out[start..out.len() - 2].contains('>') {
            out.truncate(out.len() - 2);
            let tag = if covered {
                "covered-table-cell"
            } else {
                "table-cell"
            };
            let _ = write!(out, ">{xml}</{tag}>");
        } else if let Some(end) = out[start..].find('>') {
            out.insert_str(start + end + 1, &xml);
        }
    }
}

/// A cell that is not stored has the format of its row or column.
fn blank(sheet: &Sheet, (row, column): (u32, u32)) -> Cell {
    let xf = sheet.rows.get(&row).and_then(|row| row.xf).or_else(|| {
        sheet
            .columns
            .iter()
            .find(|span| span.first <= column && column <= span.last)
            .and_then(|span| span.xf)
    });
    Cell {
        row,
        column,
        xf: xf.unwrap_or(0),
        value: Value::Blank,
        formula: None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn every_note_gets_a_cell() {
        let mut book = Workbook::default();
        for name in ["One", "Two"] {
            let mut sheet = Sheet::new(name);
            let cell = |row, column, value| Cell {
                row,
                column,
                xf: 0,
                value,
                formula: None,
            };
            sheet.cells = vec![
                cell(1, 1, Value::Number(3.)),
                cell(1, 2, Value::Blank),
                cell(3, 0, Value::Blank),
                cell(4, 0, Value::Blank),
            ];
            sheet.merges.push(Range {
                first_row: 6,
                last_row: 7,
                first_column: 0,
                last_column: 1,
            });
            for (row, column) in [(0, 5), (1, 1), (1, 4), (1, 6), (4, 0), (6, 0), (9, 2)] {
                sheet.comments.push(Comment {
                    row,
                    column,
                    author: "A & B".into(),
                    text: format!("{row} {column}\nsecond  line"),
                    visible: false,
                });
            }
            book.sheets.push(sheet);
        }
        // The blank at C2 stands for C2:G2.
        let mut storage = SheetStorage::default();
        storage.blanks.push((1, 6));
        let storage = [SheetStorage::default(), storage];
        for sheets in [2, 1] {
            book.sheets.truncate(sheets);
            let output = super::super::write_with_page(
                &book,
                &Default::default(),
                &storage[2 - sheets..],
                &Default::default(),
                &mut crate::report::Recorder::new(&crate::Options::new()),
                Default::default(),
            )
            .unwrap();
            let package = litchi_ods::Package::from_bytes(&output).unwrap();
            let workbook = package.workbook().unwrap();
            let snapshot = workbook.annotations().unwrap();
            let read: Vec<_> = snapshot
                .entries()
                .iter()
                .map(|entry| {
                    let (cell, note) = (entry.cell(), entry.annotation());
                    assert_eq!(note.creator().as_deref(), Some("A & B"));
                    (
                        cell.sheet().to_owned(),
                        cell.row(),
                        cell.column(),
                        note.text(),
                    )
                })
                .collect();
            let wanted: Vec<_> = book
                .sheets
                .iter()
                .flat_map(|sheet| sheet.comments.iter().map(|note| (&sheet.name, note)))
                .map(|(name, note)| {
                    let (row, column) = (note.row as usize, note.column as usize);
                    (name.clone(), row, column, note.text.clone())
                })
                .collect();
            assert_eq!(read, wanted);
            let sheet = &workbook.sheets()[sheets - 1];
            assert_eq!(sheet.rows.iter().map(|row| row.repeat()).sum::<usize>(), 10);
        }
    }
}
