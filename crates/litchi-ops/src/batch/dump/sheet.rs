//! Worksheet layout and cell order for batch replay.

use super::{Command, ElementKind, FileFormat, Node, Out, Result, cell_item, children, last_step};
#[cfg(any(feature = "ods", feature = "xlsb"))]
use crate::{Code, Error};

pub(super) fn sheet(out: &mut Out, sheet: &Node<'_>, index: usize, separate: bool) -> Result<()> {
    // A source style name need not exist on a fresh workbook. A set per
    // row would also split the consecutive cell writes into separate edits.
    #[cfg(feature = "ods")]
    if let Some(node) = sheet.as_ods()
        && node.dump_omits_layout()?
    {
        out.warnings.push(Error::new(
            Code::UnsupportedProperty,
            format!("dump skipped ODS row and column layout on /sheet[{index}]"),
        ));
    }
    #[cfg(feature = "xlsb")]
    if let Node::Xlsb(node) = sheet
        && node.dump_omits_layout()?
    {
        out.warnings.push(Error::new(
            Code::UnsupportedProperty,
            format!("dump skipped XLSB row and column layout on /sheet[{index}]"),
        ));
    }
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
    // Keep value-only writes consecutive. Each additional style assignment
    // would force a separate package edit when this dump is replayed.
    #[cfg(feature = "ods")]
    if std::mem::take(&mut out.omitted_cell_styles) {
        out.warnings.push(Error::new(
            Code::UnsupportedProperty,
            format!("dump skipped extended ODS cell formatting on /sheet[{index}]"),
        ));
    }
    Ok(())
}
