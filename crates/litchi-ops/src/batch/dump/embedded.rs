//! A chart depends on its final paragraph or slide. Append charts after
//! the body, story imports and drawing edits, so omitting any suffix cannot
//! change an address or reduce the room available to those edits.
use super::{Code, ElementKind, Error, FileFormat, Out, trial};
use crate::format::chart::dump::Embedded;

#[derive(Default)]
pub(super) struct Charts {
    pending: Vec<(String, Embedded)>,
    #[cfg(feature = "docx")]
    pub(super) unseen: usize,
}

impl Charts {
    pub(super) fn record(&mut self, parent: &str, chart: Embedded) {
        self.pending.push((parent.to_owned(), chart));
    }
}

pub(super) fn finish(out: &mut Out) {
    let charts = std::mem::take(&mut out.embedded);
    #[cfg(feature = "docx")]
    if charts.unseen != 0 {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!(
                "dump skipped {} DOCX charts in unsupported drawings or imported blocks",
                charts.unseen
            ),
        ));
    }
    if charts.pending.is_empty() {
        return;
    }
    let start = out.items.len();
    let mut ranks = vec![0; start];
    let mut extra = 0usize;
    let mut large = false;
    for (i, (path, chart)) in charts.pending.into_iter().enumerate() {
        if !chart.exact {
            out.warnings.push(Error::new(Code::UnsupportedProperty,format!("dump uses cached chart data at {path} and omits source links, custom styles and unrecognized chart markup")));
        }
        // The host estimate counts the growing parent part. Add the new
        // chart and embedded sheet, style parts, relationships, repeated
        // content types and the frame carried by later parent snapshots.
        extra = extra.saturating_add(128 * 1024 + 8 * chart.bytes + 8192 * i);
        large |= chart.bytes > 512 * 1024;
        out.add(&path, ElementKind::Chart, chart.props);
        ranks.push((i + 1) as u32);
    }
    let near = large
        || match out.format {
            #[cfg(feature = "docx")]
            FileFormat::Docx => super::docx::metadata_near(&out.items, extra),
            #[cfg(feature = "pptx")]
            FileFormat::Pptx => {
                super::presentation::metadata_near(&out.items, extra)
                    || 8 + 6 * out.items.len() > litchi_pptx::opened::Limits::DEFAULT.max_parts()
            },
            _ => return,
        };
    let total = out.items.len();
    trial::settle(
        out.format,
        &mut out.items,
        &mut ranks,
        near,
        &|items, _| items.count(),
        &mut |_, _, _| {},
    );
    if out.items.len() < total {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!(
                "dump skipped {} charts to stay within replay limits",
                total - out.items.len()
            ),
        ));
    }
}
