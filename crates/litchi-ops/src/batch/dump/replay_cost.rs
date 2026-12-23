//! An estimate of what replaying an XLS dump charges to the history limit.
//!
//! A replay keeps the workbook before and after every native edit, so many
//! sheets with much text approach the limit although the file is small. The
//! estimate lets a dump leave out formatting instead of failing the replay.

use super::BatchItem;
use crate::{Key, PropValue};

/// The workbook a replay starts from.
const EMPTY_BOOK: usize = 4096;
/// A sheet's own records.
const SHEET: usize = 3072;
/// A cell or row record, or a string's header in the shared table.
const RECORD: usize = 20;
/// Consecutive values share one native edit up to this much patch data, in
/// which each text is repeated.
const RUN: usize = 4 * 1024 * 1024;
const TEXT_COPIES: usize = 4;
const CHANGE: usize = 1536;

/// Items that replay in one native edit when they follow each other.
#[derive(Clone, Copy, PartialEq)]
enum Kind {
    Value,
    Height,
    Feature,
    Single,
}

fn kind(item: &BatchItem<'_>) -> Kind {
    let Some(props) = item.props.as_ref() else {
        return Kind::Single;
    };
    let has = |key: &'static str| props.get(Key::wire(key)).is_some();
    if has("numberformat") && item.path.as_deref().is_some_and(|p| p.contains("/col["))
        || has("merge")
        || has("quotePrefix") && props.len() == 1
    {
        Kind::Feature
    } else if has("height") {
        Kind::Height
    } else if has("value") {
        Kind::Value
    } else {
        Kind::Single
    }
}

/// The text of a value and the bytes it takes in the file.
fn content(item: &BatchItem<'_>) -> (usize, usize) {
    let text = item
        .props
        .as_ref()
        .and_then(|props| props.get(Key::wire("value")))
        .and_then(PropValue::as_text)
        .unwrap_or_default();
    let stored = if text.chars().all(|c| u32::from(c) < 256) {
        text.chars().count()
    } else {
        2 * text.encode_utf16().count()
    };
    (text.len(), stored + RECORD)
}

/// The history charge of all `items`, for a source file of `source` bytes.
pub(super) fn snapshot_bytes(items: &[BatchItem<'_>], source: usize) -> usize {
    let added = |item: &BatchItem<'_>| {
        if item.command.as_str() == "add" {
            SHEET
        } else {
            content(item).1
        }
    };
    let total = items.iter().map(added).sum::<usize>() + EMPTY_BOOK;
    // Repeated texts are stored once. The file bounds the replayed size,
    // unless it holds less than the empty workbook does.
    let ratio = if source > EMPTY_BOOK && source < total {
        source as f64 / total as f64
    } else {
        1.0
    };
    let both_copies = |size: usize| (2.0 * ratio * size as f64) as usize;
    let mut size = EMPTY_BOOK;
    let mut charge = 0_usize;
    let mut items = items.iter().peekable();
    while let Some(item) = items.next() {
        let run = kind(item);
        let mut patch = CHANGE + TEXT_COPIES * content(item).0;
        size += added(item);
        while let Some(next) = items.next_if(|next| run != Kind::Single && kind(next) == run) {
            let bytes = CHANGE + TEXT_COPIES * content(next).0;
            if run == Kind::Value && patch + bytes > RUN {
                charge = charge.saturating_add(both_copies(size) + patch);
                patch = 0;
            }
            size += added(next);
            patch += bytes;
        }
        charge = charge.saturating_add(both_copies(size) + patch);
    }
    charge
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::Props;

    fn set(path: &str, key: &'static str, value: &str) -> BatchItem<'static> {
        let mut item = BatchItem::new("set");
        item.path = Some(path.to_owned().into());
        item.props = Some(Props::new().with(Key::wire(key), value.to_owned()));
        item
    }

    #[test]
    fn a_feature_run_costs_one_edit_and_single_items_cost_one_each() {
        let cell = set("/sheet[1]/A1", "value", &"x".repeat(100_000));
        let merges = [
            set("/sheet[1]", "merge", "B1:C1"),
            set("/sheet[2]", "merge", "B1:C1"),
        ];
        let names = [
            set("/sheet[1]", "name", "One"),
            set("/sheet[2]", "name", "Two"),
        ];
        let cost = |rest: &[BatchItem<'static>]| {
            let items: Vec<_> = std::iter::once(cell.clone())
                .chain(rest.iter().cloned())
                .collect();
            snapshot_bytes(&items, 1 << 20)
        };
        let (base, run, single) = (cost(&[]), cost(&merges), cost(&names));
        assert!((200_000..300_000).contains(&(run - base)), "{run} {base}");
        assert!((400_000..600_000).contains(&(single - base)));
    }

    #[test]
    fn repeated_texts_are_bounded_by_the_file() {
        let items: Vec<_> = (1..=100)
            .map(|row| set(&format!("/sheet[1]/A{row}"), "height", "12"))
            .collect();
        assert!(snapshot_bytes(&items, 5000) < snapshot_bytes(&items, 0));
    }
}
