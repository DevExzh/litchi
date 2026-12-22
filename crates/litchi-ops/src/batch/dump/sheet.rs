//! Worksheet layout and cell order for batch replay.

use super::{Command, ElementKind, FileFormat, Node, Out, Result, cell_item, children, last_step};

pub(super) fn rows_and_cells(
    out: &mut Out,
    sheet: &Node<'_>,
    index: usize,
    separate: bool,
) -> Result<()> {
    // XLS row and column outlines can exist without cells. Emit layout
    // before the cell run so the batch can group consecutive scalar writes.
    #[cfg(feature = "xls")]
    if let Some(node) = sheet.as_xls() {
        node.dump_layout(index, &mut |path, props| out.set(path, props))?;
    }
    for child in children(sheet) {
        let child = child?;
        match child.kind() {
            ElementKind::Row => {
                if !matches!(
                    out.format,
                    FileFormat::Ods | FileFormat::Xlsb | FileFormat::Xls
                ) {
                    let row_path = format!("/sheet[{index}]/{}", last_step(&child));
                    let props = out.props(&child, ElementKind::Row, Command::Set, &[])?;
                    out.set(&row_path, props);
                }
                for cell in children(&child) {
                    let cell = cell?;
                    if cell.kind() == ElementKind::Cell {
                        cell_item(out, &cell, index, separate)?;
                    } else {
                        out.skip(&cell);
                    }
                }
            },
            ElementKind::Cell => cell_item(out, &child, index, separate)?,
            _ => out.skip(&child),
        }
    }
    #[cfg(feature = "xls")]
    if let Some(node) = sheet.as_xls() {
        match node.dump_merges() {
            Ok(Some(list)) => out.set(
                &format!("/sheet[{index}]"),
                crate::Props::new().with(crate::Key::wire("merge"), list),
            ),
            Ok(None) => {},
            Err(_) => out.skip_sheet_format(index, "XLS merged ranges"),
        }
    }
    Ok(())
}
