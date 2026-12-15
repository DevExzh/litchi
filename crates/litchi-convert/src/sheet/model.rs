//! The sheet converter's neutral model is owned by the XLSX authoring leaf.

pub(crate) use litchi_xlsx::authoring::model::*;

/// The first blank of each run stays in the ordered grid. Only runs longer
/// than one cell need an entry (grid index, inclusive final column).
#[derive(Default)]
pub(crate) struct BlankRuns(pub(crate) Vec<(usize, u32)>);

impl BlankRuns {
    pub(crate) fn push(&mut self, cells: &mut Vec<Cell>, row: u32, column: u32, xf: u32) {
        if let Some(previous) = cells.last()
            && previous.row == row
            && previous.xf == xf
            && previous.formula.is_none()
            && previous.value == Value::Blank
        {
            let index = cells.len() - 1;
            if let Some((_, end)) = self.0.last_mut().filter(|(i, _)| *i == index) {
                if end.checked_add(1) == Some(column) {
                    *end = column;
                    return;
                }
            } else if previous.column.checked_add(1) == Some(column) {
                self.0.push((index, column));
                return;
            }
        }
        cells.push(Cell {
            row,
            column,
            xf,
            value: Value::Blank,
            formula: None,
        });
    }
}

pub(crate) fn spans<'a>(
    cells: &'a [Cell],
    runs: Option<&'a BlankRuns>,
) -> impl Iterator<Item = (&'a Cell, u32)> {
    let mut runs = runs.map_or(&[][..], |r| r.0.as_slice()).iter().peekable();
    cells.iter().enumerate().map(move |(i, cell)| {
        let last = runs
            .next_if(|(at, _)| *at == i)
            .map_or(cell.column, |&(_, last)| last);
        (cell, last)
    })
}
