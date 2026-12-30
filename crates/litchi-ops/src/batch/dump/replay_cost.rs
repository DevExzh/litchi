//! An estimate of what replaying an XLS dump charges to the history limit.
//!
//! A replay keeps the workbook before and after every native edit, so many
//! sheets with much text approach the limit although the file is small. The
//! estimate lets a dump leave out formatting instead of failing the replay.

use super::BatchItem;
use crate::{Key, transaction::SemanticLimits};

/// The workbook a replay starts from.
const EMPTY_BOOK: usize = 4096;
/// A sheet's own records.
const SHEET: usize = 3072;
/// A cell or row record, or a string's header in the shared table.
const RECORD: usize = 20;
/// BIFF object, frame and picture store overhead, excluding variable text and image bytes.
pub(super) const PICTURE: usize = 1024;
/// Consecutive values share one native edit up to this much patch data, in
/// which each text is repeated.
const RUN: usize = 4 * 1024 * 1024;
const TEXT_COPIES: usize = 4;
const CHANGE: usize = 1536;

/// The last estimate of a dump: the number of items it covers, their history
/// and the size of the workbook they rebuild. Reset it when an item changes.
pub(super) type Memo = Option<(usize, usize, usize)>;

/// Items that replay in one native edit when they follow each other.
#[derive(Clone, Copy, PartialEq)]
enum Kind {
    Value,
    Height,
    Feature,
    Single,
}

/// Whether an item assigns this property.
#[inline(never)]
pub(super) fn assigns(item: &BatchItem<'_>, key: &'static str) -> bool {
    item.props
        .as_ref()
        .is_some_and(|props| props.get(Key::wire(key)).is_some())
}

/// What one item adds to a replay.
struct Cost {
    kind: Kind,
    /// The value in a patch, which stores it as JSON.
    escaped: usize,
    /// The bytes the item adds to the workbook.
    stored: usize,
}

/// Read an item once. The names are the ones the dump itself writes.
fn cost(item: &BatchItem<'_>) -> Cost {
    let mut kind = Kind::Single;
    let mut text = "";
    let mut extra_bytes = 0;
    let props = item
        .props
        .as_ref()
        .map_or(&[][..], |props| props.as_slice());
    if item.kind.as_deref() == Some("picture") && item.command.as_str() == "add" {
        let bytes = props
            .iter()
            .find(|(k, _)| k.as_str() == "src")
            .and_then(|(_, v)| v.as_text())
            .map_or(0, str::len);
        return Cost {
            kind,
            escaped: bytes,
            stored: PICTURE + bytes * 3 / 4,
        };
    }
    for (key, value) in props {
        kind = match key.as_str() {
            "merge" => Kind::Feature,
            "numberformat" if item.path.as_deref().is_some_and(|p| p.contains("/col[")) => {
                Kind::Feature
            },
            "quotePrefix" if props.len() == 1 => Kind::Feature,
            "height" if kind != Kind::Feature => Kind::Height,
            "evenHeader" | "evenFooter" | "firstHeader" | "firstFooter" => {
                // The string and its length fields, including room for a new HeaderFooter.
                extra_bytes += 42 + 2 * value.as_text().map_or(0, str::len);
                kind
            },
            "formula" => {
                // A formula can expand into several BIFF token bytes per
                // source character and each formula is a separate edit.
                extra_bytes = 8 * value.as_text().map_or(0, str::len);
                kind
            },
            "value" | "runs" => {
                text = value.as_text().unwrap_or_default();
                // A rich cell with its own XF assignments is an
                // independent edit, even between two scalar writes.
                if key.as_str() == "runs" && props.len() != 1 {
                    Kind::Single
                } else if kind == Kind::Single {
                    Kind::Value
                } else {
                    kind
                }
            },
            _ => kind,
        };
    }
    let (escaped, stored) = text_bytes(text);
    Cost {
        kind,
        escaped,
        stored: if item.command.as_str() == "add" {
            SHEET
        } else {
            stored + extra_bytes + RECORD
        },
    }
}

/// The bytes of a text inside a JSON string, and in the shared string table.
fn text_bytes(text: &str) -> (usize, usize) {
    let (blocks, rest) = text.as_bytes().as_chunks();
    let mut last = [b' '; BLOCK];
    last[..rest.len()].copy_from_slice(rest);
    let escapes = blocks.iter().map(escapes).sum::<usize>() + escapes(&last);
    let stored = if text.is_ascii() {
        text.len()
    } else {
        let (units, wide) = blocks
            .iter()
            .chain([&last])
            .map(code_units)
            .fold((0, false), |(sum, any), (units, wide)| {
                (sum + units, any | wide)
            });
        let units = units - (BLOCK - rest.len());
        if wide { 2 * units } else { units }
    };
    (text.len() + escapes, stored)
}

/// Blocks of a fixed size compile to vector code. A block's sum fits a `u8`.
const BLOCK: usize = 48;

/// The bytes that JSON escapes add to a block.
fn escapes(block: &[u8; BLOCK]) -> usize {
    let mut quotes = 0_u8;
    let mut controls = 0_u8;
    for &byte in block {
        quotes += u8::from(byte == b'"') + u8::from(byte == b'\\');
        controls |= u8::from(byte < 0x20);
    }
    let mut more = 0_u8;
    if controls != 0 {
        for &byte in block {
            let short = matches!(byte, b'\n' | b'\r' | b'\t' | 8 | 12);
            more += if short {
                1
            } else if byte < 0x20 {
                5
            } else {
                0
            };
        }
    }
    usize::from(quotes) + usize::from(more)
}

/// The UTF-16 length of a block, and whether it leaves Latin-1. A character
/// counts at its first byte, and twice if it needs a surrogate pair.
fn code_units(block: &[u8; BLOCK]) -> (usize, bool) {
    let mut units = 0_u8;
    let mut wide = 0_u8;
    for &byte in block {
        units += u8::from(byte & 0xC0 != 0x80) + u8::from(byte >= 0xF0);
        wide |= u8::from(byte >= 0xC4);
    }
    (usize::from(units), wide != 0)
}

/// Test the actual replay commands against the same limits before dropping
/// workbook settings or worksheet formatting. Metadata also charges each key.
pub(super) fn exceeded(
    items: &[BatchItem<'_>],
    source: usize,
    metadata_keys: usize,
    memo: &mut Memo,
) -> Option<&'static str> {
    let limits = SemanticLimits::default();
    if items.len().saturating_add(metadata_keys) > limits.max_operations() {
        return Some("batch item limit");
    }
    over_history(items, source, memo).then_some("replay history limit")
}

// Check history even if the item count will be reduced by dropping optional layout.
pub(super) fn over_history(items: &[BatchItem<'_>], source: usize, memo: &mut Memo) -> bool {
    // The estimate can be about a tenth low.
    remembered(items, source, memo).0 > SemanticLimits::default().max_snapshot_bytes() / 8 * 7
}

/// Reserve space for the existing commands first, including metadata keys.
/// Picture additions each take an independent pair of workbook snapshots.
pub(super) fn remaining(
    items: &[BatchItem<'_>],
    source: usize,
    metadata: usize,
    memo: &mut Memo,
) -> (usize, usize, usize) {
    let limits = SemanticLimits::default();
    let (history, size) = remembered(items, source, memo);
    (
        limits
            .max_operations()
            .saturating_sub(items.len().saturating_add(metadata)),
        (limits.max_snapshot_bytes() / 4 * 3).saturating_sub(history),
        // Start with the workbook the existing commands rebuild. Charging the
        // full source here would count pictures before they have been added.
        size,
    )
}

fn remembered(items: &[BatchItem<'_>], source: usize, memo: &mut Memo) -> (usize, usize) {
    if let Some((count, history, size)) = *memo
        && count == items.len()
    {
        return (history, size);
    }
    let (history, size) = estimate(items, source, true);
    *memo = Some((items.len(), history, size));
    (history, size)
}

/// The history charge of all `items`, for a source file of `source` bytes.
#[cfg(test)]
fn snapshot_bytes(items: &[BatchItem<'_>], source: usize) -> usize {
    estimate(items, source, true).0
}

/// Best effort may publish each value separately. Reserve those snapshots
/// before putting optional sheet settings after the cells.
pub(super) fn separate_limit(
    items: &[BatchItem<'_>],
    source: usize,
    metadata: usize,
) -> Option<&'static str> {
    let limits = SemanticLimits::default();
    if items.len().saturating_add(metadata) > limits.max_operations() {
        return Some("batch item limit");
    }
    (estimate(items, source, false).0 > limits.max_snapshot_bytes() / 8 * 7)
        .then_some("replay history limit")
}

/// Estimated history and resulting workbook size.
pub(super) fn estimate(items: &[BatchItem<'_>], source: usize, grouped: bool) -> (usize, usize) {
    let mut size = EMPTY_BOOK;
    // The sizes of the workbook at each edit, and all patches.
    let mut sizes = 0_usize;
    let mut patches = 0_usize;
    let mut patch = 0;
    let mut run = Kind::Single;
    for item in items {
        let Cost {
            kind,
            escaped,
            stored,
        } = cost(item);
        let bytes = CHANGE + TEXT_COPIES * escaped;
        let joins = grouped
            && kind == run
            && run != Kind::Single
            && !(run == Kind::Value && patch + bytes > RUN);
        if !joins && patch > 0 {
            sizes = sizes.saturating_add(size);
            patches = patches.saturating_add(patch);
            patch = 0;
        }
        run = kind;
        size += stored;
        patch += bytes;
    }
    if patch > 0 {
        sizes = sizes.saturating_add(size);
        patches = patches.saturating_add(patch);
    }
    // Repeated texts are stored once. The file bounds the replayed size,
    // unless it holds less than the empty workbook does.
    let ratio = if grouped && source > EMPTY_BOOK && source < size {
        source as f64 / size as f64
    } else {
        1.0
    };
    // An edit keeps the workbook before and after it.
    let history = patches.saturating_add((2.0 * ratio * sizes as f64) as usize);
    (
        history,
        if source > EMPTY_BOOK {
            size.min(source)
        } else {
            size
        },
    )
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
    fn a_run_array_with_a_cell_format_needs_its_own_edit() {
        let mut item = set("/sheet[1]/A1", "runs", r#"[{"text":"x","italic":true}]"#);
        assert!(cost(&item).kind == Kind::Value);
        item.props
            .as_mut()
            .unwrap()
            .push(Key::wire("font.bold"), true);
        assert!(cost(&item).kind == Kind::Single);
    }

    #[test]
    fn picture_source_counts_toward_replay_history() {
        let mut picture = BatchItem::new("add");
        picture.kind = Some("picture".into());
        picture.props = Some(
            Props::new()
                .with(Key::wire("height"), "5")
                .with(Key::wire("src"), "a".repeat(40000)),
        );
        assert_eq!(cost(&picture).stored, PICTURE + 30000);
        assert_eq!(remaining(&[], 1 << 20, 0, &mut None).2, EMPTY_BOOK);
        assert_eq!(
            remaining(std::slice::from_ref(&picture), 1 << 20, 0, &mut None).2,
            EMPTY_BOOK + PICTURE + 30000
        );
        assert!(snapshot_bytes(&[picture], 0) > 60000);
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
    fn changing_between_heights_and_values_keeps_another_pair_of_images() {
        let height = set("/sheet[1]/row[1]", "height", "12");
        let value = set("/sheet[1]/A1", "value", "");
        let one_run = snapshot_bytes(&[height.clone(), height.clone()], 0);
        let separate = one_run + 2 * (EMPTY_BOOK + RECORD);
        assert_eq!(
            snapshot_bytes(&[height.clone(), value.clone()], 0),
            separate
        );
        assert_eq!(snapshot_bytes(&[value, height], 0), separate);
    }

    #[test]
    fn repeated_texts_are_bounded_by_the_file() {
        let items: Vec<_> = (1..=100)
            .map(|row| set(&format!("/sheet[1]/A{row}"), "height", "12"))
            .collect();
        assert!(snapshot_bytes(&items, 5000) < snapshot_bytes(&items, 0));
    }

    #[test]
    fn text_is_counted_as_a_patch_and_a_workbook_store_it() {
        for (text, stored) in [
            (String::new(), 0),
            ("plain".into(), 5),
            ("é\"ü".repeat(60), 180),
            ("a日\u{1f600}".repeat(30), 240),
            ("block boundary \"".repeat(9), 144),
            ("\"\\\n\r\t\u{8}\u{c}\u{1}\u{1f}".repeat(40), 360),
            ("é\"".into(), 2),
            ("日本\u{1f600}\\".into(), 10),
        ] {
            let json = serde_json::to_string(&text).unwrap();
            assert_eq!(text_bytes(&text), (json.len() - 2, stored), "{text:?}");
        }
    }
}
