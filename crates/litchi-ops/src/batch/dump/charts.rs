//! Warnings for chart frames left out of workbook dumps.
use super::{Code, Error, Node, Out};

/// Warn once when the worksheet has charts. Only its drawing is read: chart
/// data does not have to be readable, and a sheet whose drawing is damaged
/// does not hide the warnings of the others.
pub(super) fn warn_skipped(out: &mut Out, sheet: &Node<'_>, index: usize) {
    let omitted = match sheet {
        #[cfg(feature = "ods")]
        Node::Ods(node) => node.dump_omits_charts(),
        #[cfg(feature = "xlsx")]
        Node::Xlsx(node) => node.dump_omits_charts(),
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
