//! Warnings for omitted workbook charts and worksheet drawings.
use super::{Code, Error, Node, Out};

/// The charts to add once every sheet has its cells: a chart takes its values
/// from them, also from those of a later sheet.
#[cfg(any(feature = "xlsb", feature = "xlsx"))]
#[derive(Default)]
pub(super) struct Charts {
    charts: Vec<(usize, crate::Props<'static>)>,
    #[cfg(feature = "xlsb")]
    markup: usize,
}

#[cfg(feature = "xlsb")]
impl Charts {
    pub(super) fn emit(self, out: &mut Out) {
        for (sheet, props) in self.charts {
            out.add(
                &format!("/sheet[{sheet}]"),
                crate::ElementKind::Chart,
                props,
            );
        }
    }
}

#[cfg(feature = "xlsx")]
impl Charts {
    /// Try a prefix of the charts after the rest of the workbook has settled.
    /// A rejected addition can never remove an earlier validation or comment.
    pub(super) fn extend(mut self, out: &mut Out) {
        let base = out.items.len();
        let mut keep = self.charts.len().min(
            crate::transaction::SemanticLimits::default()
                .max_operations()
                .saturating_sub(base),
        );
        for (sheet, props) in self.charts.iter_mut().take(keep) {
            out.add(
                &format!("/sheet[{sheet}]"),
                crate::ElementKind::Chart,
                std::mem::take(props),
            );
        }
        for attempt in 0..4 {
            if keep == 0 || super::trial::accepts(out.format, &out.items) {
                break;
            }
            keep = if attempt == 3 { 0 } else { keep / 2 };
            out.items.truncate(base + keep);
        }
        for group in self.charts.chunk_by(|a, b| a.0 == b.0) {
            if keep < group.len() {
                let sheet = group[0].0;
                let count = group.len() - keep;
                let first = keep + 1;
                out.warnings.push(Error::new(Code::UnsupportedElement,
                    format!("dump skipped charts on /sheet[{sheet}] ({count}, first at /sheet[{sheet}]/chart[{first}])")));
            }
            keep = keep.saturating_sub(group.len());
        }
    }
}

/// XLSX image links suffice for a warning even when a drawing is damaged.
/// Only open chart parts of families that the dump can replay.
pub(super) fn warn_skipped(out: &mut Out, sheet: &Node<'_>, index: usize) {
    let omitted: crate::Result<bool> = match sheet {
        #[cfg(feature = "ods")]
        Node::Ods(node) => node.dump_omits_charts(),
        #[cfg(feature = "xlsx")]
        Node::Xlsx(node) => {
            let links = node.dump_drawing_links();
            warn_objects(out, index, links.images, links.present && !links.charts);
            if !links.charts {
                return;
            }
            Ok(node
                .dump_charts(&mut |props| out.charts.charts.push((index, props)))
                .unwrap_or(true))
        },
        #[cfg(feature = "xlsb")]
        Node::Xlsb(node) => {
            let links = node.dump_drawing_links();
            warn_objects(out, index, links.images, links.present && !links.charts);
            if !links.charts {
                return;
            }
            let (charts, skipped) = node.dump_charts(&mut out.charts.markup);
            let sheet = charts.into_iter().map(|props| (index, props));
            out.charts.charts.extend(sheet);
            Ok(skipped)
        },
        _ => return,
    };
    if omitted.unwrap_or(false) {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped charts on /sheet[{index}]"),
        ));
    }
}

#[cfg(any(feature = "xlsb", feature = "xlsx"))]
fn warn_objects(out: &mut Out, index: usize, images: bool, drawing: bool) {
    if images {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped pictures on /sheet[{index}]"),
        ));
    } else if drawing {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped the drawing on /sheet[{index}]"),
        ));
    }
}
