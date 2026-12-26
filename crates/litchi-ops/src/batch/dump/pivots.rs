//! Recreate small worksheet pivots after all their source cells are available.

use super::{Code, ElementKind, Error, Node, Out, Props};
use crate::BatchMode;
use litchi_core::FileFormat;
use litchi_xlsx::{Address, Rect};

#[derive(Default)]
pub(super) struct Pivots {
    plans: Vec<(usize, Rect, Option<Rect>, Props<'static>)>,
}

fn skipped(out: &mut Out, index: usize) {
    out.warnings.push(Error::new(
        Code::UnsupportedElement,
        format!("dump skipped XLSX pivot tables on /sheet[{index}]"),
    ));
}

impl Pivots {
    pub(super) fn collect(&mut self, sheet: &Node<'_>, index: usize, out: &mut Out) {
        let Some(node) = sheet.as_xlsx().filter(|n| n.dump_omits_pivots()) else {
            return;
        };
        if let Some((area, pages, props)) = node.dump_pivot() {
            self.plans.push((index, area, pages, props));
        } else {
            skipped(out, index);
        }
    }

    pub(super) fn emit(self, out: &mut Out) {
        if self.plans.is_empty() {
            return;
        }
        // A report add owns a workbook history entry. Limit the number of
        // entries and their input, including all escaped worksheet text.
        let bounded = self.plans.len() <= 8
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
        if bounded {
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
                    && let Some((_, area, pages, _)) =
                        self.plans.iter().find(|(i, _, _, _)| *i == index)
                    && Address::from_a1(cell)
                        .is_ok_and(|at| area.contains(at) || pages.is_some_and(|p| p.contains(at)))
                {
                    continue;
                }
                out.items.push(item.clone());
            }
            for (index, _, _, props) in &self.plans {
                out.add(
                    &format!("/sheet[{index}]"),
                    ElementKind::PivotTable,
                    props.clone(),
                );
            }
            if crate::create(FileFormat::Xlsx)
                .and_then(|f| f.batch(&out.items, BatchMode::Atomic))
                .is_ok()
            {
                return;
            }
            out.items = original;
        }
        for (index, _, _, _) in self.plans {
            skipped(out, index);
        }
    }
}
