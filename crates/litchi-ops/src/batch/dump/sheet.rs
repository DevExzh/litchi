//! Worksheet layout and cell order for batch replay.

use super::{Command, ElementKind, FileFormat, Node, Out, Result, cell_item, children, last_step};
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
use crate::{Code, Error};

pub(super) fn sheet(out: &mut Out, sheet: &Node<'_>, index: usize, separate: bool) -> Result<()> {
    #[cfg(feature = "xlsx")]
    if sheet
        .as_xlsx()
        .is_some_and(|node| node.dump_omits_sparklines())
    {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped sparklines on /sheet[{index}]"),
        ));
    }
    // A source style name need not exist on a fresh workbook. A set per
    // row would also split the consecutive cell writes into separate edits.
    #[cfg(feature = "ods")]
    if let Some(node) = sheet.as_ods()
        && node.dump_omits_layout()?
    {
        out.skip_sheet_format(index, "ODS row and column layout");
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
    // A formatting item per cell would split consecutive values into
    // separate workbook commits and could exhaust the replay budget.
    #[cfg(any(feature = "ods", feature = "xls"))]
    if std::mem::take(&mut out.omitted_cell_styles) {
        let omitted = if out.format == FileFormat::Xls {
            "XLS text rotation, reading order, diagonals and border colors"
        } else {
            "extended ODS cell formatting"
        };
        out.skip_sheet_format(index, omitted);
    }
    Ok(())
}
