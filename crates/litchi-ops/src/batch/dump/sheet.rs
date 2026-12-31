//! Worksheet layout and cell order for batch replay.

use super::{Command, ElementKind, FileFormat, Node, Out, Result, cell_item, children, last_step};

pub(super) fn rows_and_cells(
    out: &mut Out,
    sheet: &Node<'_>,
    index: usize,
    separate: bool,
) -> Result<()> {
    #[cfg(feature = "xlsx")]
    let mut bands = super::xlsx::Rows::default();
    for child in children(sheet) {
        let child = child?;
        match child.kind() {
            ElementKind::Row => {
                if !matches!(
                    out.format,
                    FileFormat::Ods | FileFormat::Xlsb | FileFormat::Xls
                ) {
                    let props = out.props(&child, ElementKind::Row, Command::Set, &[])?;
                    if !props.is_empty() {
                        #[cfg(feature = "xlsx")]
                        if let Some(n) = child.as_xlsx().and_then(|node| node.number()) {
                            bands.push(out, index, n, props);
                        } else {
                            out.set(&format!("/sheet[{index}]/{}", last_step(&child)), props);
                        }
                        #[cfg(not(feature = "xlsx"))]
                        out.set(&format!("/sheet[{index}]/{}", last_step(&child)), props);
                    }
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
    #[cfg(feature = "xlsx")]
    bands.finish(out, index);
    Ok(())
}

/// Only worksheet layout outside populated rows is optional. Keep the
/// original order so replay sees the row run before the cell run.
#[cfg(feature = "xls")]
#[derive(Default)]
pub(super) struct XlsLayout {
    pub(super) needs_default_width: bool,
    extras: Vec<Extra>,
    /// Formats and geometry of all sheets, which replay as one edit.
    late: Vec<(usize, String, crate::Props<'static>)>,
    /// Where those items are in the dump. The last extras are theirs.
    late_slots: std::ops::Range<usize>,
    /// The layout of formatted columns, to write if their formats are dropped.
    unformatted: Vec<Unformatted>,
}

/// A column item without its number format.
#[cfg(feature = "xls")]
struct Unformatted {
    /// Where the sheet's layout belongs in the dump.
    slot: usize,
    sheet: usize,
    path: String,
    props: crate::Props<'static>,
}

#[cfg(feature = "xls")]
struct Extra {
    slot: usize,
    sheet: usize,
    height_only: bool,
}

#[cfg(feature = "xls")]
fn plain(props: &crate::Props<'_>) -> bool {
    props
        .iter()
        .all(|(k, _)| matches!(k.as_str(), "width" | "hidden"))
}

#[cfg(feature = "xls")]
impl XlsLayout {
    pub(super) fn emit(
        &mut self,
        out: &mut Out,
        node: &crate::format::xls::Node<'_>,
        sheet: usize,
    ) -> Result<()> {
        let [heights, columns, arrays, pivots, needs_default_width] =
            node.dump_layout(sheet, &mut |path, props, extra| {
                if props.get(crate::Key::wire("numberformat")).is_some() {
                    let mut rest = crate::Props::new();
                    for (key, value) in props.iter() {
                        if !key.eq_ignore_ascii_case("numberformat") {
                            rest.push(key.clone(), value.clone());
                        }
                    }
                    if !rest.is_empty() {
                        self.unformatted.push(Unformatted {
                            slot: out.items.len(),
                            sheet,
                            path: path.to_owned(),
                            props: rest,
                        });
                    }
                    self.late.push((sheet, path.to_owned(), props));
                    return;
                }
                if extra && path.contains("/col[") && plain(&props) {
                    out.xls_runs.widths.defer(sheet, path, props);
                    return;
                }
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
        self.needs_default_width = needs_default_width;
        if pivots {
            out.warnings.push(super::Error::new(
                super::Code::UnsupportedElement,
                format!("dump skipped XLS pivot tables on /sheet[{sheet}]"),
            ));
        }
        if columns {
            out.xls_runs.widths.omit(sheet);
        }
        for (omitted, what) in [
            (heights, "XLS empty-row heights at the batch item limit"),
            (arrays, "XLS array formula ranges"),
        ] {
            if omitted {
                out.skip_sheet_format(sheet, what);
            }
        }
        Ok(())
    }

    /// Collect what needs the cells of the sheet to exist.
    pub(super) fn after_cells(
        &mut self,
        out: &mut Out,
        node: &crate::format::xls::Node<'_>,
        sheet: usize,
    ) {
        // Keep scalar values adjacent so replay can insert them all at once.
        let mut skipped = false;
        for (column, (first, last, count)) in
            std::mem::take(&mut out.prefixes.0).into_iter().enumerate()
        {
            if count == 0 {
                continue;
            }
            if last + 1 - first != count {
                skipped = true;
                continue;
            }
            let at = crate::format::workbook::Label::range(
                (column as u32, first),
                (column as u32, last),
            );
            self.late.push((
                sheet,
                format!("/sheet[{sheet}]/{}", at.as_str()),
                crate::Props::new().with(crate::Key::wire("quotePrefix"), true),
            ));
        }
        if skipped {
            out.skip_sheet_format(sheet, "noncontiguous XLS quote prefixes");
        }
        match node.dump_merges() {
            Ok(Some(list)) => self.late.push((
                sheet,
                format!("/sheet[{sheet}]"),
                crate::Props::new().with(crate::Key::wire("merge"), list),
            )),
            Ok(None) => {},
            Err(_) => out.skip_sheet_format(sheet, "XLS merged ranges"),
        }
    }

    /// Write the collected items after every sheet and before the sheet
    /// settings, which may protect a sheet.
    pub(super) fn after_sheets(&mut self, out: &mut Out) {
        self.late_slots.start = out.items.len();
        for (sheet, path, props) in std::mem::take(&mut self.late) {
            self.extras.push(Extra {
                slot: out.items.len(),
                sheet,
                height_only: false,
            });
            out.set(&path, props);
        }
        self.late_slots.end = out.items.len();
    }

    /// Rebase layout positions when plain values and their formats become
    /// separate commands. The last entry maps the old end of the list.
    pub(super) fn remap(&mut self, slots: &[usize]) {
        for extra in &mut self.extras {
            extra.slot = slots[extra.slot];
        }
        for column in &mut self.unformatted {
            column.slot = slots[column.slot];
        }
        self.late_slots = slots[self.late_slots.start]..slots[self.late_slots.end];
    }

    /// Drop the late items when they take the replay beyond its item or history
    /// limit. What the dump writes without them has priority.
    fn fit_late(&mut self, out: &mut Out, source: usize) {
        if self.late_slots.is_empty() {
            return;
        }
        let Some(limit) = super::replay_cost::exceeded(&out.items, source, 0, &mut None) else {
            return;
        };
        let kept = self.extras.len() - self.late_slots.len();
        for group in self.extras[kept..].chunk_by(|a, b| a.sheet == b.sheet) {
            let dropped: Vec<_> = [
                ("numberformat", "column number formats"),
                ("quotePrefix", "quote prefixes"),
                ("merge", "merged ranges"),
            ]
            .into_iter()
            .filter(|(key, _)| {
                group
                    .iter()
                    .any(|extra| super::replay_cost::assigns(&out.items[extra.slot], key))
            })
            .map(|(_, name)| name)
            .collect();
            out.skip_sheet_format(
                group[0].sheet,
                &format!("XLS {} at the {limit}", dropped.join(", ")),
            );
        }
        self.extras.truncate(kept);
        out.items.drain(self.late_slots.clone());
        self.write_unformatted(out);
    }

    /// Outlines retain their original position. Defer other geometry until
    /// all features that previously fit have claimed their space.
    fn write_unformatted(&mut self, out: &mut Out) {
        let mut columns = std::mem::take(&mut self.unformatted);
        columns.retain_mut(|column| {
            if plain(&column.props) {
                out.xls_runs.widths.defer(
                    column.sheet,
                    &column.path,
                    std::mem::take(&mut column.props),
                );
                false
            } else {
                true
            }
        });
        if columns.is_empty() {
            return;
        }
        let mut columns = columns.into_iter().peekable();
        let mut extras = std::mem::take(&mut self.extras).into_iter().peekable();
        for (slot, item) in std::mem::take(&mut out.items).into_iter().enumerate() {
            while let Some(column) = columns.next_if(|column| column.slot == slot) {
                self.write_column(out, column);
            }
            if let Some(extra) = extras.next_if(|extra| extra.slot == slot) {
                self.extras.push(Extra {
                    slot: out.items.len(),
                    ..extra
                });
            }
            out.items.push(item);
        }
        for column in columns {
            self.write_column(out, column);
        }
    }

    fn write_column(&mut self, out: &mut Out, column: Unformatted) {
        self.extras.push(Extra {
            slot: out.items.len(),
            sheet: column.sheet,
            height_only: false,
        });
        out.set(&column.path, column.props);
    }

    /// `source` is the size of the dumped file.
    pub(super) fn finish(mut self, out: &mut Out, source: usize) {
        self.fit_late(out, source);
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
                    if super::replay_cost::assigns(&out.items[item.slot], "width") {
                        out.xls_runs.widths.omit(item.sheet);
                    }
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

/// A column of prefixed text needs only one formatting item on replay.
#[cfg(feature = "xls")]
#[derive(Default)]
pub(super) struct Prefixes(Vec<(u32, u32, u32)>);

#[cfg(feature = "xls")]
impl Prefixes {
    pub(super) fn record(&mut self, column: u32, row: u32) {
        let i = column as usize;
        if self.0.len() <= i {
            self.0.resize(i + 1, (0, 0, 0));
        }
        let (first, last, n) = &mut self.0[i];
        if *n == 0 || row < *first {
            *first = row;
        }
        *last = (*last).max(row);
        *n += 1;
    }
}
