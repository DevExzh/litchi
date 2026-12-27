//! Replay worksheet settings after cells so consecutive cell writes
//! can share a transaction.

use super::{BatchItem, Out, Props, trial};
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

    pub(super) fn finish(mut self, out: &mut Out, sheets: usize) {
        if !self.pending.is_empty() {
            self.emit_layout(out, sheets);
        }
        if !self.pictures.is_empty() {
            emit_pictures(out, self.pictures, sheets);
        }
    }

    fn emit_layout(&mut self, out: &mut Out, sheets: usize) {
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
        for (sheet, props) in self.pending.drain(..) {
            if skip || out.items.len() >= limits.max_operations() {
                out.skip_sheet_format(sheet, "ODS sheet layout or auto-filter at the replay limit");
            } else {
                out.set(&format!("/sheet[{sheet}]"), props);
            }
        }
    }
}

// A picture can refer to a member embedded by an earlier picture. Keep
// them in order and let trial replay remove only suffixes of this list.
fn emit_pictures(out: &mut Out, pictures: crate::format::ods::Pictures, sheets: usize) {
    let limits = SemanticLimits::default();
    let required = out.items.len();
    let slots = limits.max_operations().saturating_sub(required);
    let mut skipped = vec![false; sheets + 1];
    let mut owners = Vec::new();
    pictures.emit(slots, &mut |sheet, props, loss| match (props, loss) {
        (Some(props), _) => {
            owners.push(sheet);
            out.add(
                &format!("/sheet[{sheet}]"),
                crate::ElementKind::Picture,
                props,
            )
        },
        (None, Some((i, reason))) => out.warnings.push(crate::Error::new(
            crate::Code::UnsupportedProperty,
            format!(
                "dump skipped {reason} or unsupported ODS pictures on /sheet[{sheet}]/picture[{i}]"
            ),
        )),
        (None, None) => {
            skipped[sheet] = true;
        },
    });
    let count = out.items.len() - required;
    if count != 0 && history(&mut out.items.iter()) > limits.max_snapshot_bytes() / 4 {
        let mut ranks = vec![0; required];
        ranks.extend((1u32..).take(count));
        trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            true,
            &history,
            &mut |_, rank, _| skipped[owners[rank as usize - 1]] = true,
        );
    }
    for (sheet, omitted) in skipped.into_iter().enumerate() {
        if !omitted {
            continue;
        }
        out.skip_sheet_format(
            sheet,
            "unreplayable ODS pictures or pictures beyond replay limits",
        );
    }
}

// Count both sides of each publication. This only decides when to try
// replay and how far to retreat after a refusal, never which cells to drop.
fn history(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    let mut bytes = 4096usize;
    let mut total = 0usize;
    for item in items {
        bytes = bytes.saturating_add(if item.kind.as_deref() == Some("picture") {
            4096
        } else {
            128
        });
        if let Some(props) = &item.props {
            for (_, value) in props.iter() {
                bytes = bytes.saturating_add(32 + value.as_text().map_or(0, str::len));
            }
        }
        total = total.saturating_add(bytes.saturating_mul(2));
    }
    total
}
