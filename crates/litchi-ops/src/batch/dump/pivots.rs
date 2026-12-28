//! Recreate small worksheet pivots after all their source cells are available.

use super::{Code, ElementKind, Error, Node, Out};
use crate::BatchMode;
use litchi_core::FileFormat;
use litchi_xlsx::{Address, Rect};

#[derive(Default)]
pub(super) struct Pivots {
    sheets: Vec<usize>,
    controls: Vec<usize>,
}

fn skipped(out: &mut Out, index: usize) {
    out.warnings.push(Error::new(
        Code::UnsupportedElement,
        format!("dump skipped XLSX pivot tables on /sheet[{index}]"),
    ));
}

impl Pivots {
    pub(super) fn collect(&mut self, sheet: &Node<'_>, index: usize) {
        if sheet.as_xlsx().is_some_and(|node| node.has_slicers()) {
            self.controls.push(index);
        }
        if sheet.as_xlsx().is_some_and(|node| node.dump_omits_pivots()) {
            self.sheets.push(index);
        }
    }

    /// Returns the sheets and areas of the pivots that the commands recreate
    /// together with their merged labels.
    pub(super) fn emit(self, out: &mut Out, file: &crate::File) -> Vec<(usize, Rect)> {
        let mut added = Vec::new();
        let recreated = if self.sheets.is_empty() {
            Vec::new()
        } else {
            self.replay(out, file, &mut added)
        };
        for index in self.controls {
            if !added.contains(&index) {
                skipped_slicers(out, index);
            }
        }
        recreated
    }

    #[cold]
    fn replay(
        &self,
        out: &mut Out,
        file: &crate::File,
        added: &mut Vec<usize>,
    ) -> Vec<(usize, Rect)> {
        // A report add owns a workbook history entry. Limit the number of
        // entries and their input, including all escaped worksheet text.
        let bounded = self.sheets.len() <= 8
            && out.items.len() <= 8192
            && out
                .items
                .iter()
                .filter_map(|i| i.props.as_ref())
                .flat_map(|p| p.iter())
                .filter_map(|(_, v)| v.as_text())
                .map(str::len)
                .sum::<usize>()
                < 1024 * 1024;
        if !bounded {
            for &index in &self.sheets {
                skipped(out, index);
            }
            return Vec::new();
        }
        let mut plans = Vec::new();
        for &index in &self.sheets {
            if let Ok(sheet) = file.get(&format!("/sheet[{index}]"))
                && let Some((area, pages, props, fields)) = sheet
                    .as_xlsx()
                    .and_then(|n| n.dump_pivot(self.controls.contains(&index)))
            {
                plans.push((index, area, pages, props, fields));
            } else {
                skipped(out, index);
            }
        }
        if !plans.is_empty() {
            let original = std::mem::take(&mut out.items);
            // A saved output cell would block the add. Only omit it if the
            // source headings, values and layout actually reproduce a pivot.
            for item in &original {
                if let Some((sheet, cell)) = item
                    .path
                    .as_deref()
                    .and_then(|p| p.strip_prefix("/sheet["))
                    .and_then(|p| p.split_once("]/"))
                    && let Ok(index) = sheet.parse::<usize>()
                    && let Some((_, area, pages, _, _)) =
                        plans.iter().find(|(i, _, _, _, _)| *i == index)
                    && Address::from_a1(cell)
                        .is_ok_and(|at| area.contains(at) || pages.is_some_and(|p| p.contains(at)))
                {
                    continue;
                }
                out.items.push(item.clone());
            }
            for (index, _, _, props, _) in &plans {
                out.add(
                    &format!("/sheet[{index}]"),
                    ElementKind::PivotTable,
                    props.clone(),
                );
            }
            // Trial the bounded set of controls in the same history as
            // their reports. A damaged control can still leave a valid pivot.
            let start = out.items.len();
            let mut remaining = 16;
            for (index, ..) in &plans {
                if remaining > 0 && self.controls.contains(index) {
                    let path = format!("/sheet[{index}]");
                    if let Ok(sheet) = file.get(&path)
                        && let Some(requests) =
                            sheet.as_xlsx().and_then(|n| n.dump_slicers(remaining))
                    {
                        remaining -= requests.len();
                        added.push(*index);
                        for props in requests {
                            out.add(&path, ElementKind::Slicer, props);
                        }
                    }
                }
            }
            let trial = |out: &Out| {
                crate::create(FileFormat::Xlsx).and_then(|f| f.batch(&out.items, BatchMode::Atomic))
            };
            let mut replay = trial(out);
            if replay.is_err() && !added.is_empty() {
                added.clear();
                out.items.truncate(start);
                replay = trial(out);
            }
            if let Ok(replay) = replay
                && plans
                    .iter()
                    .try_for_each(|(index, area, pages, _, fields)| {
                        let path = format!("/sheet[{index}]");
                        let a = file.get(&path).ok()?;
                        let b = replay.file().get(&path).ok()?;
                        a.as_xlsx()?
                            .same_pivot_output(b.as_xlsx()?, *area, *pages, fields)
                    })
                    .is_some()
            {
                return plans.into_iter().map(|plan| (plan.0, plan.1)).collect();
            }
            added.clear();
            out.items = original;
        }
        for (index, _, _, _, _) in plans {
            skipped(out, index);
        }
        Vec::new()
    }
}

fn skipped_slicers(out: &mut Out, index: usize) {
    out.warnings.push(Error::new(
        Code::UnsupportedElement,
        format!("dump skipped XLSX slicers on /sheet[{index}]"),
    ));
}
