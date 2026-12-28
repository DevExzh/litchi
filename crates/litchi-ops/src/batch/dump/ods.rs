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
                    !plain_cell(p)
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

fn plain_cell(props: &Props<'_>) -> bool {
    props.len() == 1
        && ["value", "text", "formula"]
            .iter()
            .any(|&k| props.get(Key::wire(k)).is_some())
}

// Bound both trial modes by the more expensive publication pattern.
// Keep the conservative grid charge. Both modes publish consecutive
// picture additions on a sheet together, including shared resources.
struct Work {
    bytes: usize,
    left: usize,
}

impl Work {
    fn grid(items: &[BatchItem<'_>]) -> Self {
        let mut work = Self {
            bytes: 4096,
            left: 192 * 1024 * 1024,
        };
        for item in items {
            if let Some(props) = &item.props {
                work.grow(props, 1024);
            }
            if !work.charge() {
                break;
            }
        }
        work
    }

    fn grow(&mut self, props: &Props<'_>, markup: usize) {
        self.bytes = self.bytes.saturating_add(markup);
        for (_, v) in props.iter() {
            self.bytes = self.bytes.saturating_add(v.as_text().map_or(0, str::len));
        }
    }

    fn charge(&mut self) -> bool {
        self.left = self.left.saturating_sub(self.bytes);
        self.left > 0
    }
}

#[derive(Clone, Default)]
struct Omitted {
    count: usize,
    index: u32,
    name: String,
}

impl Omitted {
    fn add(&mut self, count: usize, index: u32, name: &str) {
        if self.count == 0 || index < self.index {
            self.index = index;
            self.name = name.chars().take(120).collect();
        }
        self.count += count;
    }
}

// A picture can refer to a member embedded by an earlier picture. Keep
// them in order and let trial replay remove only suffixes of this list.
fn emit_pictures(out: &mut Out, pictures: crate::format::ods::Pictures, sheets: usize) {
    use crate::format::ods::PictureItem;
    let limits = SemanticLimits::default();
    let required = out.items.len();
    let mut work = Work::grid(&out.items);
    let mut skipped = vec![Omitted::default(); sheets + 1];
    let mut owners = Vec::new();
    pictures.emit(&mut |sheet, item| {
        match item {
            PictureItem::Add(index, props) => {
                // A picture with effects also writes a graphic style.
                let styled = props.iter().any(|(key, _)| {
                    matches!(
                        key.as_str(),
                        "rotation" | "brightness" | "contrast" | "opacity" | "shadow" | "crop"
                    )
                });
                let before = work.bytes;
                work.grow(&props, if styled { 3072 } else { 1024 });
                let shared = owners.last().is_some_and(|&(owner, _)| owner == sheet);
                let cost = if shared { work.bytes - before } else { work.bytes };
                work.left = work.left.saturating_sub(cost);
                if out.items.len() >= limits.max_operations() || work.left == 0 {
                    return false;
                }
                owners.push((sheet, index));
                out.add(
                    &format!("/sheet[{sheet}]"),
                    crate::ElementKind::Picture,
                    props,
                );
            },
            PictureItem::Limit { count, index, name } => skipped[sheet].add(count, index, &name),
            PictureItem::Grouped(i,name)=>out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedProperty,
                format!("dump skipped grouped ODS picture {name:?} on /sheet[{sheet}]/picture[{i}]"),
            )),
            PictureItem::Omitted(i, name) => out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedProperty,
                format!(
                    "dump skipped ODS picture {name:?} on /sheet[{sheet}]/picture[{i}]: replay cannot restore it at this position"
                ),
            )),
            PictureItem::Warning(i, reason) => out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedProperty,
                format!(
                    "dump skipped {reason} or unsupported ODS pictures on /sheet[{sheet}]/picture[{i}]"
                ),
            )),
            PictureItem::Unsupported => out.skip_sheet_format(sheet, "unsupported ODS pictures"),
        }
        true
    });
    let count = owners.len();
    if count != 0 && history(&mut out.items.iter()) > limits.max_snapshot_bytes() / 4 {
        let mut ranks = vec![0; required];
        ranks.extend((1u32..).take(count));
        trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            true,
            &|items, _| history(items),
            &mut |_, rank, item| {
                let (sheet, index) = owners[rank as usize - 1];
                let name = item
                    .props
                    .as_ref()
                    .and_then(|props| props.get(Key::wire("name")))
                    .and_then(crate::PropValue::as_text)
                    .unwrap_or_default();
                skipped[sheet].add(1, index, name);
            },
        );
    }
    for (sheet, loss) in skipped.into_iter().enumerate() {
        if loss.count > 0 {
            let plural = if loss.count == 1 { "" } else { "s" };
            let name = if loss.name.is_empty() {
                String::new()
            } else {
                format!(" ({:?})", loss.name)
            };
            out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedProperty,
                format!(
                    "dump skipped {} ODS picture{plural} at the replay limit starting at /sheet[{sheet}]/picture[{}]{name}",
                    loss.count, loss.index
                ),
            ));
        }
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn best_effort_charges_each_plain_cell_before_pictures() {
        let mut items = Vec::new();
        for _ in 0..200 {
            let mut sheet = BatchItem::new("add");
            sheet.props = Some(Props::new().with(Key::wire("name"), "Tab"));
            items.push(sheet);
            for _ in 0..10 {
                let mut cell = BatchItem::new("set");
                cell.props = Some(Props::new().with(Key::wire("value"), "plain"));
                items.push(cell);
            }
        }
        assert_eq!(Work::grid(&items).left, 0);
    }
}
