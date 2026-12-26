//! The notes of cells.

use std::borrow::Cow;
use std::fmt::Write as _;

use super::cells::push_run_text;
use crate::shared::odf::xml::push_escaped;
use crate::sheet::model::*;

/// The notes of a sheet by row and column.
pub(super) struct Notes<'a> {
    notes: &'a [Comment],
    /// The place of each note in the order of the cells: the cell and the
    /// index of the note in one number.
    places: Vec<u64>,
}

/// The row, the column and the index of a note take 20, 14 and 30 bits.
fn place(row: u32, column: u32) -> u64 {
    u64::from(row) << 44 | u64::from(column) << 30
}

fn cell_of(place: u64) -> (u32, u32) {
    ((place >> 44) as u32, (place >> 30) as u32 & 0x3fff)
}

/// A cell list and its blank runs (see [`SheetStorage::blanks`]).
pub(super) type Grid<'a> = (Cow<'a, [Cell]>, Cow<'a, [(usize, u32)]>);

impl<'a> Notes<'a> {
    pub(super) fn new(sheet: &'a Sheet) -> Self {
        let mut places: Vec<u64> = sheet
            .comments
            .iter()
            .zip(0u64..1 << 30)
            .filter(|(note, _)| {
                note.row < litchi_sheet::ROWS && note.column < litchi_sheet::COLUMNS
            })
            .map(|(note, index)| place(note.row, note.column) | index)
            .collect();
        places.sort_unstable();
        // The first of several notes of a cell counts.
        places.dedup_by_key(|place| *place >> 30);
        Self {
            notes: &sheet.comments,
            places,
        }
    }

    fn get(&self, cell: &Cell) -> Option<&'a Comment> {
        let first = place(cell.row, cell.column);
        let at = self.places.partition_point(|place| *place < first);
        let found = self.places.get(at)?;
        (found >> 30 == first >> 30).then(|| &self.notes[(found & 0x3fff_ffff) as usize])
    }

    pub(super) fn at(&self, cell: &Cell) -> bool {
        !self.places.is_empty() && self.get(cell).is_some()
    }

    /// The cells of the sheet, with one of its own for every note.
    pub(super) fn grid(&self, sheet: &'a Sheet, runs: &'a [(usize, u32)]) -> Grid<'a> {
        let stored = |&(row, column): &(u32, u32)| {
            sheet
                .cells
                .binary_search_by_key(&(row, column), |cell| (cell.row, cell.column))
                .is_ok_and(|at| runs.binary_search_by_key(&at, |run| run.0).is_err())
        };
        if self.places.iter().all(|place| stored(&cell_of(*place))) {
            return (Cow::Borrowed(sheet.cells.as_slice()), Cow::Borrowed(runs));
        }
        let mut grid = (
            Vec::with_capacity(sheet.cells.len() + self.places.len()),
            vec![],
        );
        let mut notes = self.places.iter().map(|place| cell_of(*place)).peekable();
        let mut runs = runs.iter().peekable();
        for (at, cell) in sheet.cells.iter().enumerate() {
            while let Some(note) = notes.next_if(|note| *note < (cell.row, cell.column)) {
                put(&mut grid, blank(sheet, note), note.1);
            }
            let run = runs.next_if(|run| run.0 == at);
            let last = run.map_or(cell.column, |run| run.1);
            // Split a run of blanks at its notes.
            let mut first = cell.column;
            loop {
                let note = notes.next_if(|note| note.0 == cell.row && note.1 <= last);
                let end = note.map_or(last + 1, |note| note.1);
                for (first, end) in [(first, end), (end, end + u32::from(note.is_some()))] {
                    if first < end {
                        let mut cell = cell.clone();
                        cell.column = first;
                        put(&mut grid, cell, end - 1);
                    }
                }
                if note.is_none() {
                    break;
                }
                first = end + 1;
            }
        }
        for note in notes {
            put(&mut grid, blank(sheet, note), note.1);
        }
        (Cow::Owned(grid.0), Cow::Owned(grid.1))
    }

    /// Put the note of a cell into its element, which starts at `start`.
    pub(super) fn write(&self, out: &mut String, start: usize, cell: &Cell, covered: bool) {
        let Some(note) = self.get(cell) else {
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

/// Add a cell that stands for its columns up to `last`.
#[inline(never)]
fn put(grid: &mut (Vec<Cell>, Vec<(usize, u32)>), cell: Cell, last: u32) {
    if cell.column < last {
        grid.1.push((grid.0.len(), last));
    }
    grid.0.push(cell);
}

/// A cell that is not stored has the format of its row or column.
#[inline(never)]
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
