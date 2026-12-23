//! Keep optional bar commands after the workbook and cell plan so they
//! cannot split a cell run or spend the last slots those commands need.
use super::{Code, ElementKind, Error, Node, Out, Props};
use crate::transaction::SemanticLimits;

#[derive(Default)]
pub(super) struct Bars(Vec<(usize, Vec<Props<'static>>, bool)>);

impl Bars {
    pub(super) fn collect(&mut self, sheet: &Node<'_>, index: usize) {
        if let Some(node) = sheet.as_xlsx() {
            let (bars, skipped) = node.dump_data_bars().unwrap_or_else(|_| (Vec::new(), true));
            if skipped || !bars.is_empty() {
                self.0.push((index, bars, skipped));
            }
        }
    }

    pub(super) fn emit(self, out: &mut Out) {
        for (index, bars, mut skipped) in self.0 {
            let path = format!("/sheet[{index}]");
            for props in bars {
                if out.items.len() >= SemanticLimits::default().max_operations() {
                    skipped = true;
                    break;
                }
                out.add(&path, ElementKind::ConditionalFormatting, props);
            }
            if skipped {
                out.warnings.push(Error::new(
                    Code::UnsupportedElement,
                    format!("dump skipped data bars on {path}"),
                ));
            }
        }
    }
}
