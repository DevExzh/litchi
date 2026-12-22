//! Worksheet layout and cell order for batch replay.

use super::{Command, ElementKind, FileFormat, Node, Out, Result, cell_item, children, last_step};

pub(super) fn rows_and_cells(
    out: &mut Out,
    sheet: &Node<'_>,
    index: usize,
    separate: bool,
) -> Result<()> {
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

/// Only worksheet layout outside populated rows is optional. Keep the
/// original order so replay sees the row run before the cell run.
#[cfg(feature = "xls")]
#[derive(Default)]
pub(super) struct XlsLayout {
    extras: Vec<Extra>,
}

#[cfg(feature = "xls")]
struct Extra {
    slot: usize,
    sheet: usize,
    height_only: bool,
}

#[cfg(feature = "xls")]
impl XlsLayout {
    pub(super) fn emit(
        &mut self,
        out: &mut Out,
        node: &crate::format::xls::Node<'_>,
        sheet: usize,
    ) -> Result<()> {
        let (skipped_heights, skipped_columns) =
            node.dump_layout(sheet, &mut |path, props, extra| {
                if extra {
                    self.extras.push(Extra {
                        slot: out.items.len(),
                        sheet,
                        height_only: props.len() == 1
                            && props.get(crate::Key::wire("height")).is_some(),
                    });
                }
                out.set(path, props);
            })?;
        if skipped_heights {
            out.skip_sheet_format(sheet, "XLS empty-row heights at the batch item limit");
        }
        if skipped_columns {
            out.skip_sheet_format(sheet, "XLS column widths or visibility");
        }
        Ok(())
    }

    pub(super) fn finish(self, out: &mut Out) {
        let limit = crate::transaction::SemanticLimits::default().max_operations();
        if out.items.len() <= limit || self.extras.is_empty() {
            return;
        }
        // Reserve space for cells, sheet settings and metadata across the
        // workbook, then prefer outline and hidden markers to empty heights.
        let mut room = limit.saturating_sub(out.items.len() - self.extras.len());
        let mut markers = self.extras.iter().filter(|item| !item.height_only).count();
        let mut drop = Vec::new();
        for group in self.extras.chunk_by(|a, b| a.sheet == b.sheet) {
            let heights = group.iter().filter(|item| item.height_only).count();
            let keep_heights = heights <= room.saturating_sub(markers);
            let start = drop.len();
            for item in group {
                if !item.height_only {
                    markers -= 1;
                }
                if room == 0 || (item.height_only && !keep_heights) {
                    drop.push(item.slot);
                } else {
                    room -= 1;
                }
            }
            if drop.len() > start {
                let skipped = if !keep_heights && drop.len() - start == heights {
                    "XLS empty-row heights at the batch item limit"
                } else {
                    "XLS row and column layout at the batch item limit"
                };
                out.skip_sheet_format(group[0].sheet, skipped);
            }
        }
        let mut drop = drop.into_iter().peekable();
        let mut slot = 0;
        out.items.retain(|_| {
            let keep = drop.next_if_eq(&slot).is_none();
            slot += 1;
            keep
        });
    }
}
