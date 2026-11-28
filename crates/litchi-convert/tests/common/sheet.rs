//! Snapshots of XLS, XLSX and XLSB workbooks: sheet names and the displayed
//! values of non-empty cells, sheet by sheet in row-major order.

use litchi_convert::FileFormat;
use litchi_core::sheet::{Cell as _, CellValue, WorkbookTrait as _, Worksheet as _};

use super::{Block, Snapshot};

/// The snapshot of an XLS, XLSX or XLSB workbook.
pub(crate) fn snapshot(bytes: &[u8], format: FileFormat) -> Snapshot {
    match format {
        FileFormat::Xlsb => xlsb(bytes),
        FileFormat::Xls | FileFormat::Xlsx => {
            unimplemented!("snapshot extraction for {format:?} is added with the sheet converters")
        },
        other => panic!("{other:?} is not a spreadsheet format"),
    }
}

/// The displayed form of a cell value shared by every spreadsheet format;
/// `None` for an empty cell.
pub(crate) fn display(value: &CellValue) -> Option<String> {
    match value {
        CellValue::Empty => None,
        other => Some(format!("{other:?}")),
    }
}

fn xlsb(bytes: &[u8]) -> Snapshot {
    let workbook = litchi_xlsb::workbook::Workbook::new(std::io::Cursor::new(bytes.to_vec()))
        .expect("XLSB opens");
    let mut blocks = Vec::new();
    for index in 0..workbook.worksheet_count() {
        let sheet = workbook.worksheet_by_index(index).expect("XLSB worksheet");
        blocks.push(Block::Sheet(sheet.name().to_owned()));
        let mut cells: Vec<Block> = sheet
            .cells()
            .filter_map(|cell| {
                let cell = cell.ok()?;
                Some(Block::Cell {
                    row: cell.row(),
                    column: cell.column(),
                    value: display(cell.value())?,
                })
            })
            .collect();
        cells.sort_by_key(|block| match block {
            Block::Cell { row, column, .. } => (*row, *column),
            _ => (u32::MAX, u32::MAX),
        });
        blocks.extend(cells);
    }
    Snapshot { blocks }
}
