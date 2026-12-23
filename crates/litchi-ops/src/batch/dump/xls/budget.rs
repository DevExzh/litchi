//! Space for workbook commands after the sheet and cell commands of a fresh XLS.

use crate::{BatchItem, Key, PropValue, Props, transaction::SemanticLimits};

use super::Sheet;

// The reversible BIFF8 cell patch counts JSON payloads in both directions.
const PATCH: usize = 4 * 1024 * 1024;

pub(super) fn print_before_lock(props: &Props<'_>) -> bool {
    props.iter().any(|(key, _)| {
        matches!(
            key.as_str(),
            "printArea" | "printTitleRows" | "printTitleCols"
        )
    })
}

fn split(props: &Props<'_>) -> bool {
    props.get(Key::wire("protect")).is_some() && print_before_lock(props)
}

/// Reserve all existing items first. The batch header occupies a wire
/// slot, and the metadata transaction counts each assignment.
pub(super) fn plan(
    items: &[BatchItem<'static>],
    sheets: &[Sheet],
    settings: &Props<'_>,
    metadata: &Props<'_>,
    locking: bool,
    source: usize,
) -> Result<(), &'static str> {
    let limits = SemanticLimits::default();
    let splits = if locking {
        sheets.iter().filter(|(_, p)| split(p)).count()
    } else {
        0
    };
    let extra = usize::from(!settings.is_empty()) + sheets.len() + splits;
    if items.len() + extra + metadata.len() > limits.max_operations() {
        return Err("batch item limit");
    }
    let mut cost = History::default();
    for item in items {
        let Some(props) = &item.props else { continue };
        let path = item.path.as_deref().unwrap_or_default();
        if let Some(value) = props.get(Key::wire("value")) {
            cost.cell(path, value);
        } else if path.contains("/row[") {
            // Layout comes before cell insertion, so these rows are new
            // and the native editor stages them in one run.
            cost.image += 32;
            cost.stage(512);
        } else {
            cost.finish_run();
            // A new sheet needs a full template. For a format change
            // allow a cell XF, font and number format in addition to
            // any text in the properties.
            cost.edit(
                props,
                if item.kind.as_deref() == Some("sheet") {
                    1024
                } else {
                    192
                },
            );
        }
    }
    cost.finish_run();
    for (_, p) in sheets {
        cost.edit(p, 512);
    }
    for _ in 0..splits + usize::from(!settings.is_empty()) {
        cost.snapshot();
    }
    if !metadata.is_empty() {
        cost.edit(metadata, 1024);
    }
    if cost.retained(source) > limits.max_snapshot_bytes() / 16 * 15 {
        return Err("replay history limit");
    }

    Ok(())
}

/// Estimate the two retained CFB images per edit as the workbook grows.
/// Consecutive scalar values and new rows share a snapshot. Charge the
/// other commands separately.
struct History {
    bytes: usize,
    snapshots: usize,
    image: usize,
    run: usize,
    row: Option<usize>,
}

impl Default for History {
    fn default() -> Self {
        // Empty compound file, standard styles and sector allocation overhead.
        Self {
            bytes: 0,
            snapshots: 0,
            image: 8192,
            run: 0,
            row: None,
        }
    }
}

impl History {
    // A cell format or shared string is often reused many times. Scale the
    // growing CFB images by the observed file size, without discounting
    // patch data or the fixed per-edit charge.
    fn retained(&self, source: usize) -> usize {
        let images = if source > 4096 && source < self.image {
            (self.snapshots as f64 * (source as f64 / self.image as f64)) as usize
        } else {
            self.snapshots
        };
        self.bytes.saturating_add(images)
    }

    fn snapshot(&mut self) {
        self.snapshots = self.snapshots.saturating_add(self.image.saturating_mul(2));
        self.bytes = self.bytes.saturating_add(4096);
    }

    fn finish_run(&mut self) {
        if self.run != 0 {
            self.snapshot();
            self.run = 0;
        }
    }

    fn edit(&mut self, props: &Props<'_>, records: usize) {
        self.image = self.image.saturating_add(records);
        for (key, v) in props.iter() {
            if let Some(text) = v.as_text() {
                // Formula tokens can expand beyond UTF-16 source text.
                let width = if key.as_str() == "formula" { 8 } else { 2 };
                self.image = self.image.saturating_add(text.len().saturating_mul(width));
            }
        }
        self.snapshot();
        self.row = None;
    }

    fn cell(&mut self, path: &str, value: &PropValue<'_>) {
        let text = value.as_text().unwrap_or_default();
        // Both cell insertion and interning a new shared string carry
        // the text in their forward and inverse operations. Allow space
        // for the addresses, sheet names, XF fingerprints and JSON keys.
        let escaped = text
            .bytes()
            .map(|b| match b {
                0..=31 => 6,
                b'"' | b'\\' => 2,
                _ => 1,
            })
            .sum::<usize>();
        let row = path
            .rsplit_once(|c: char| !c.is_ascii_digit())
            .and_then(|(_, r)| r.parse().ok());
        if row != self.row {
            self.image = self.image.saturating_add(32);
            self.row = row;
        }
        // BIFF8 stores ASCII text one byte per character. Account for
        // continuation headers and the extra allocation table sectors.
        let width = if text.is_ascii() { 1 } else { 2 };
        let string = width * text.len();
        self.image = self.image.saturating_add(24 + string + string / 64);
        self.stage(768 + 4 * escaped);
    }

    fn stage(&mut self, payload: usize) {
        // The native XLS editor splits an oversized patch, halving the
        // candidate run on a refusal. Reserve history for those snapshots
        // without adding commands or breaking up the actual batch.
        if self.run.saturating_add(payload) > PATCH / 2 {
            self.finish_run();
        }
        self.bytes = self.bytes.saturating_add(payload);
        self.run = self.run.saturating_add(payload);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn lock() -> Props<'static> {
        Props::new().with(Key::wire("workbook.lockStructure"), true)
    }

    #[test]
    fn item_limit_accounts_for_only_the_required_splits() {
        let limit = SemanticLimits::default().max_operations();
        let items = vec![BatchItem::new("set"); limit - 2];
        let mut sheets = vec![(
            "/sheet[1]".to_owned(),
            Props::new()
                .with(Key::wire("printArea"), "A1:C3")
                .with(Key::wire("zoom"), 120),
        )];
        assert!(plan(&items, &sheets, &lock(), &Props::new(), true, 0).is_ok());
        sheets[0].1.push(Key::wire("protect"), true);
        assert_eq!(
            plan(&items, &sheets, &lock(), &Props::new(), true, 0),
            Err("batch item limit")
        );
    }

    #[test]
    fn large_values_share_bounded_runs_when_history_has_room() {
        let mut item = BatchItem::new("set");
        item.props = Some(Props::new().with(Key::wire("value"), "x".repeat(4096)));
        let mut items = vec![item; 1280];
        for (i, item) in items.iter_mut().enumerate() {
            item.path = Some(format!("/sheet[1]/A{}", i + 1).into());
        }
        let sheets = vec![
            (
                "/sheet[1]".to_owned(),
                Props::new().with(Key::wire("zoom"), 120)
            );
            48
        ];
        assert_eq!(
            plan(&items, &sheets, &lock(), &Props::new(), true, 0),
            Err("replay history limit")
        );
        plan(&items, &[], &lock(), &Props::new(), true, 0).unwrap();
    }
}
