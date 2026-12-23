//! Warnings for pictures and chart frames left out of workbook dumps.
use super::{Code, Error, Node, Out};

/// XLSX image links suffice for a warning even when a drawing is damaged.
/// Confirm chart frames only on sheets with chart relationships.
pub(super) fn warn_skipped(out: &mut Out, sheet: &Node<'_>, index: usize) {
    let omitted = match sheet {
        #[cfg(feature = "xlsx")]
        Node::Xlsx(node) => {
            let links = node.dump_drawing_links();
            if links.images {
                out.warnings.push(Error::new(
                    Code::UnsupportedElement,
                    format!("dump skipped pictures on /sheet[{index}]"),
                ));
            }
            if !links.charts {
                return;
            }
            node.dump_omits_charts()
        },
        #[cfg(feature = "xlsb")]
        Node::Xlsb(node) => node.dump_omits_charts(),
        _ => return,
    };
    if omitted.unwrap_or(false) {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped charts on /sheet[{index}]"),
        ));
    }
}
