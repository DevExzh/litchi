//! Warnings for omitted workbook charts and worksheet drawings.
use super::{Code, Error, Node, Out};

/// The charts to add once every sheet has its cells: a chart takes its values
/// from them, also from those of a later sheet.
#[cfg(feature = "xlsb")]
#[derive(Default)]
pub(super) struct Charts {
    charts: Vec<(usize, crate::Props<'static>)>,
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

/// XLSX image links suffice for a warning even when a drawing is damaged.
/// Detect omitted charts per sheet without opening chart parts.
pub(super) fn warn_skipped(out: &mut Out, sheet: &Node<'_>, index: usize) {
    let omitted: crate::Result<bool> = match sheet {
        #[cfg(feature = "ods")]
        Node::Ods(node) => node.dump_omits_charts(),
        #[cfg(feature = "xlsx")]
        Node::Xlsx(node) => {
            let links = node.dump_drawing_links();
            if links.present && !out.xlsx_core {
                let (pictures, objects) = out.xlsx_drawings.collect(node, index, links.images);
                warn_objects(out, index, pictures, objects);
            }
            if !links.charts {
                return;
            }
            node.dump_omits_charts()
        },
        #[cfg(feature = "xlsb")]
        Node::Xlsb(node) => {
            let links = node.dump_drawing_links();
            warn_objects(
                out,
                index,
                links.images,
                links.present && !links.charts && !links.images,
            );
            if !links.charts {
                return;
            }
            let (charts, skipped) = node.dump_charts(&mut out.xlsb_charts.markup);
            let sheet = charts.into_iter().map(|props| (index, props));
            out.xlsb_charts.charts.extend(sheet);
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
    }
    if drawing {
        let what = if out.format == litchi_core::FileFormat::Xlsx {
            "shapes"
        } else {
            "the drawing"
        };
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped {what} on /sheet[{index}]"),
        ));
    }
}
