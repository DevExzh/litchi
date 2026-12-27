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
        if out.format != litchi_core::FileFormat::Ods {
            return;
        }
        let limits = SemanticLimits::default();
        // The batch counts the version marker and the grid before it reaches
        // any drawing. Even omitting every picture cannot free those slots.
        let limit = limits.max_operations();
        let overfull = out.items.len() > limit;
        if let Some(first) = out.items.get(limit) {
            let path = first
                .path
                .as_deref()
                .or(first.parent.as_deref())
                .unwrap_or("/");
            let count = out.items.len() - limit;
            out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedElement,
                format!("dump reached the ODS replay limit at {path} ({count} commands omitted)"),
            ));
            out.items.truncate(limit);
        }
        if !overfull && self.pending.is_empty() && self.pictures.is_empty() {
            return;
        }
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
        if skip && (overfull || !self.pictures.is_empty()) {
            // A style in each assignment forces a separate snapshot per cell.
            // Keep the values and formulas together when even the grid alone
            // would use the budget reserved for pictures and layout.
            let mut first = None;
            for item in &mut out.items {
                if let Some(path) = item.path.as_deref()
                    && path.starts_with("/sheet[")
                    && path.contains("]/")
                    && let Some(props) = &mut item.props
                    && props.len() > 1
                    && (props.get(Key::wire("value")).is_some()
                        || props.get(Key::wire("formula")).is_some())
                {
                    first.get_or_insert(path);
                    *props = std::mem::take(props)
                        .into_iter()
                        .filter(|(key, _)| matches!(key.as_str(), "value" | "formula"))
                        .collect();
                }
            }
            if let Some(path) = first {
                out.warnings.push(crate::Error::new(crate::Code::UnsupportedProperty,
                    format!("dump skipped ODS cell formatting starting at {path} to stay within the replay limit")));
            }
        }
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
            .emit(slots, remaining, bytes, &mut |sheet, props, loss| match (props, loss) {
                (Some(props), _) => out.add(
                    &format!("/sheet[{sheet}]"),
                    crate::ElementKind::Picture,
                    props,
                ),
                (None, Some((i, reason))) => out.warnings.push(crate::Error::new(
                    crate::Code::UnsupportedProperty,
                    format!("dump skipped {reason} or unsupported ODS pictures on /sheet[{sheet}]/picture[{i}]"),
                )),
                (None, None) => out.skip_sheet_format(
                    sheet,
                    "unreplayable ODS pictures or pictures beyond replay limits",
                ),
            });
    }
}
