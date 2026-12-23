//! Replay the outline and print titles after the last cell edit. A grouped
//! sheet cannot be spliced by the ordinary cell writer.

use super::{Out, Props};
use crate::{Key, format::ods::Node, transaction::SemanticLimits};

#[derive(Default)]
pub(super) struct Layout {
    pending: Vec<(usize, Props<'static>)>,
    xml_bytes: usize,
}

impl Layout {
    pub(super) fn collect(&mut self, out: &mut Out, node: &Node<'_>, index: usize) {
        if node.omitted_filter() {
            out.skip_sheet_format(index, "ODS auto-filter conditions or multiple ranges");
        }
        let mut skipped = false;
        if let Some((props, bytes)) = node.dump_bands(&mut skipped)
            && !props.is_empty()
        {
            self.xml_bytes = bytes;
            self.pending.push((index, props));
        }
        if skipped {
            out.skip_sheet_format(index, "ODS unsupported outline or print titles");
        }
    }

    pub(super) fn finish(self, out: &mut Out, sheets: usize) {
        if self.pending.is_empty() {
            return;
        }
        let limits = SemanticLimits::default();
        // Bound the extra snapshots by the uncompressed XML and the
        // number of edits. Consecutive content cells share a transaction.
        let edits = out
            .items
            .iter()
            .filter(|item| {
                item.props.as_ref().is_some_and(|p| {
                    p.len() != 1
                        || !["value", "formula", "text"]
                            .iter()
                            .any(|&k| p.get(Key::wire(k)).is_some())
                })
            })
            .count();
        let bytes = self
            .xml_bytes
            .saturating_add(out.items.len().saturating_mul(256))
            .saturating_add(4096);
        let snapshots = edits
            .saturating_add(sheets * 3)
            .saturating_add(self.pending.len());
        let skip = bytes.saturating_mul(snapshots).saturating_mul(2) > limits.max_snapshot_bytes();
        for (sheet, props) in self.pending {
            if skip || out.items.len() >= limits.max_operations() {
                out.skip_sheet_format(sheet, "ODS sheet layout or auto-filter at the replay limit");
            } else {
                out.set(&format!("/sheet[{sheet}]"), props);
            }
        }
    }
}
