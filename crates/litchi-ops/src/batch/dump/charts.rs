//! Warnings for omitted workbook charts and worksheet drawings.
use super::{Code, Error, Node, Out};

/// XLSX image links suffice for a warning even when a drawing is damaged.
/// Detect omitted charts per sheet without opening chart parts.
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
            node.dump_omits_charts()
        },
        #[cfg(feature = "xlsb")]
        Node::Xlsb(node) => {
            let links = node.dump_drawing_links();
            warn_objects(out, index, links.images, links.present && !links.charts);
            Ok(links.charts)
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
