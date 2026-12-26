//! Replay worksheet settings after cells so consecutive cell writes
//! can share a transaction.

use super::{Out, Props};
use crate::{Key, format::ods::Node, transaction::SemanticLimits};

#[derive(Default)]
pub(super) struct Layout {
    pending: Vec<(usize, Props<'static>)>,
    xml_bytes: usize,
    pictures: crate::format::ods::Pictures,
}

impl Layout {
    pub(super) fn collect(&mut self, out: &mut Out, node: &Node<'_>, index: usize) {
        self.pictures.collect(node, index);
        if node.has_conditional_formats() {
            out.skip_sheet_format(index, "ODS conditional formatting");
        }
        let mut skipped = false;
        let mut omitted_filter = false;
        if let Some(props) = node.dump_bands(&mut skipped, &mut omitted_filter, &mut self.xml_bytes)
            && !props.is_empty()
        {
            self.pending.push((index, props));
        }
        if omitted_filter {
            out.skip_sheet_format(index, "ODS auto-filter conditions or multiple ranges");
        }
        if skipped {
            out.skip_sheet_format(index, "ODS unsupported outline or print titles");
        }
    }

    pub(super) fn finish(self, out: &mut Out, sheets: usize) {
        if self.pending.is_empty() && self.pictures.is_empty() {
            return;
        }
        let limits = SemanticLimits::default();
        // Charge the text in full, plus a per-item allowance for compressed
        // markup. Charging the entire XML repeatedly would count styles and
        // other omitted parts in every snapshot.
        let mut bytes = 4096_usize;
        let edits = out
            .items
            .iter()
            .filter(|item| {
                item.props.as_ref().is_some_and(|p| {
                    for (_, value) in p.iter() {
                        bytes = bytes.saturating_add(32 + value.as_text().map_or(0, str::len));
                    }
                    p.len() != 1
                        || !["value", "formula", "text"]
                            .iter()
                            .any(|&k| p.get(Key::wire(k)).is_some())
                })
            })
            .count();
        bytes = bytes.saturating_add(self.xml_bytes / 16);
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
        let remaining = limits
            .max_snapshot_bytes()
            .saturating_sub(bytes.saturating_mul(snapshots).saturating_mul(2));
        let slots = limits.max_operations().saturating_sub(out.items.len() + 1);
        self.pictures
            .emit(slots, remaining, bytes, &mut |sheet, props, offset| match props {
                Some(props) => out.add(
                    &format!("/sheet[{sheet}]"),
                    crate::ElementKind::Picture,
                    props,
                ),
                None if offset.is_some() => out.warnings.push(crate::Error::new(
                    crate::Code::UnsupportedProperty,
                    format!("dump skipped intra-cell offsets or unsupported ODS pictures on /sheet[{sheet}]/picture[{}]",offset.unwrap_or_default()),
                )),
                None => out.skip_sheet_format(
                    sheet,
                    "unreplayable ODS pictures or pictures beyond replay limits",
                ),
            });
    }
}
