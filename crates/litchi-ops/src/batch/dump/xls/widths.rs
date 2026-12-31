//! Column geometry and the fitted row heights that depend on it.

use super::super::{Out, Props, Result, replay_cost};
use crate::format::xls::Xls;
use crate::value::{Length, LengthStyle};

#[derive(Default)]
pub(in crate::batch::dump) struct Widths {
    columns: Vec<(usize, String, Props<'static>)>,
    missing: Vec<bool>,
}

impl Widths {
    pub(in crate::batch::dump) fn omit(&mut self, sheet: usize) {
        if sheet >= self.missing.len() {
            self.missing.resize(sheet + 1, false);
        }
        self.missing[sheet] = true;
    }

    pub(in crate::batch::dump) fn defer(
        &mut self,
        sheet: usize,
        path: &str,
        props: Props<'static>,
    ) {
        if self.columns.len() < crate::transaction::SemanticLimits::default().max_operations() {
            self.columns.push((sheet, path.to_owned(), props));
        } else {
            self.omit(sheet);
        }
    }
}

pub(in crate::batch::dump) fn emit(out: &mut Out, book: &Xls, source: usize) -> Result<()> {
    let mut widths = std::mem::take(&mut out.xls_runs.widths);
    if !widths.columns.is_empty() {
        let start = out.items.len();
        let before = out
            .items
            .iter()
            .position(|item| {
                replay_cost::assigns(item, "protect")
                    || replay_cost::assigns(item, "workbook.lockStructure")
            })
            .unwrap_or(start);
        for (_, path, props) in &mut widths.columns {
            out.set(path, std::mem::take(props));
        }
        out.items[before..].rotate_right(widths.columns.len());
        // Widths may each cost a separate edit. Keep all previously
        // replayable commands, including those following protection.
        if replay_cost::separate_limit(&out.items, source, 0).is_some() {
            out.items.drain(before..before + widths.columns.len());
            for (sheet, _, _) in std::mem::take(&mut widths.columns) {
                widths.omit(sheet);
            }
        }
    }
    if widths.missing.is_empty() {
        return Ok(());
    }
    for (sheet, &missing) in widths.missing.iter().enumerate() {
        if missing {
            out.skip_sheet_format(sheet, "XLS column widths or visibility");
        }
    }
    // Excel fits wrapped text to the replayed widths. On a sheet whose
    // geometry is incomplete retain the saved height in points instead.
    let reader = book.owner().reader_ref()?;
    for item in &mut out.items {
        let Some((tab, row)) = item.path.as_deref().and_then(|p| p.split_once("/row[")) else {
            continue;
        };
        if let Some(sheet) = index(tab)
            && widths.missing.get(sheet) == Some(&true)
            && let Some(n) = row.strip_suffix(']').and_then(|r| r.parse::<usize>().ok())
            && let Some(grid) = reader.sheets()[sheet - 1].parsed_worksheet_index()
            && let Some(layout) = reader.xls_worksheet(grid)?.row_layout((n - 1) as u16)
            && let Some(props) = &mut item.props
        {
            props.retain(&mut |key, value| {
                if key == "height" && value.as_text() == Some("auto") {
                    let length = Length::from_twips(i32::from(layout.height_twips()));
                    *value = length.display(LengthStyle::Points).to_string().into();
                }
                true
            });
        }
    }
    Ok(())
}

pub(in crate::batch::dump) fn index(path: &str) -> Option<usize> {
    path.strip_prefix("/sheet[")?
        .strip_suffix(']')?
        .parse()
        .ok()
}
