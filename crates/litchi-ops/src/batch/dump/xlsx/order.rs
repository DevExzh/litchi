//! The place of each command in a replay, and how much it can retain.
use super::{BatchItem, Key, Label, SemanticLimits, extent, row_sheet, sheet_number};
use super::{COLUMNS, NAMES, PROTECTION};

/// Bring `items` into the order of their replay. Those from `required` on are
/// the optional ones, whose labels follow the `rows` labels of the row
/// commands. Returns the number of each item's label, or zero.
pub(super) fn arrange(
    items: &mut [BatchItem<'static>],
    required: usize,
    rows: usize,
    labels: &[Label],
    used: &[bool],
) -> Vec<u32> {
    const LONG_BAND: usize = 500;
    let optional = &labels[rows..];
    let sheets = items.iter().filter(|i| i.kind.as_deref() == Some("sheet"));
    let sheets = sheets.count();
    // A name added after a formula can rebind it, and a reference needs its
    // sheet. Declare all sheets and names first in that case.
    let first = optional.iter().any(|label| label.what == NAMES)
        || (sheets > 0 && items[..required].iter().any(refers_to_sheet));
    let mut slots = vec![0; sheets + 2];
    // The new workbook has the first sheet already, which takes its name.
    let named = |item: &BatchItem<'_>| {
        let props = item.props.as_ref();
        item.path.as_deref() == Some("/sheet[1]")
            && props.is_some_and(|props| props.get(Key::wire("name")).is_some())
    };
    slots[1] = items.iter().position(named).unwrap_or(0);
    let mut tab = 1;
    let mut row = 0;
    let mut tags = vec![0_u32; items.len()];
    // The part of the batch, the place in it, and the order at that place.
    let mut keys: Vec<(u8, usize, usize)> = Vec::with_capacity(items.len());
    for (i, item) in items[..required].iter().enumerate() {
        let props = item.props.as_ref();
        let has = |key| props.is_some_and(|props| props.get(Key::wire(key)).is_some());
        let path = item.path.as_deref();
        let sheet = item.kind.as_deref() == Some("sheet");
        let mut part = 2;
        if sheet {
            tab += 1;
            slots[tab] = i;
        }
        if i <= slots[1] || (sheet && first) {
            part = 0;
        } else if path == Some("/") && has("workbook.lockStructure") {
            // A print area changes the names, which a locked workbook
            // refuses.
            part = 5;
        } else if path.and_then(row_sheet).is_some() {
            if rows != 0 {
                row += 1;
                tags[i] = row;
            }
            // Behind the cells, no other edit retains so many rows.
            if extent(item) > LONG_BAND {
                part = 3;
            }
        }
        keys.push((part, i, 0));
    }
    for (i, label) in optional.iter().enumerate() {
        tags[required + i] = (rows + i + 1) as u32;
        keys.push(match label.what {
            NAMES => (
                1,
                usize::from(label.name.is_none_or(|n| used.get(n) != Some(&true))),
                i,
            ),
            super::AREA | super::TITLES if first => (1, 0, i),
            // Columns are cheaper before the grid has grown.
            COLUMNS => (2, slots.get(label.sheet).copied().unwrap_or(0), i + 1),
            // Protection follows every edit of its sheet.
            PROTECTION => (4, i, 0),
            _ => (2, required + i, 0),
        });
    }
    let mut from: Vec<_> = (0..items.len()).collect();
    from.sort_by_key(|&i| keys[i]);
    // Follow the cycles in place. A second list would hold the whole batch
    // twice.
    for i in 0..from.len() {
        let mut at = i;
        while from[at] != i {
            let next = std::mem::replace(&mut from[at], at);
            items.swap(at, next);
            tags.swap(at, next);
            at = next;
        }
        from[at] = at;
    }
    tags
}

fn refers_to_sheet(item: &BatchItem<'_>) -> bool {
    if item.kind.as_deref() == Some("cells") {
        return true;
    }
    item.props
        .as_ref()
        .and_then(|props| props.get(Key::wire("formula")))
        .and_then(crate::PropValue::as_text)
        .is_some_and(|formula| {
            formula.contains('!') && formula.split('"').step_by(2).any(|part| part.contains('!'))
        })
}

/// Whether a replay can come near a limit. A quarter of the history leaves
/// room for what the coarse measure does not see.
pub(super) fn near_limit(items: &[BatchItem<'static>], grid_only: bool) -> bool {
    const MANY_ROWS: usize = 30_000;
    const LONG_TEXT: usize = 4 * 1024 * 1024;
    let rows = items.iter().filter(|item| {
        let path = item.path.as_deref();
        path.is_some_and(|path| path.contains(':') && row_sheet(path).is_some())
    });
    let mut fields = 0;
    let mut text = 0;
    for item in items {
        let Some(props) = &item.props else { continue };
        if matches!(
            item.kind.as_deref(),
            Some("cells" | "conditionalFormatting")
        ) {
            fields += props.len();
        }
        for (_, v) in props.iter() {
            text += v.as_text().map_or(0, str::len);
        }
    }
    // Text with many entity references can reach a reader limit
    // well before the byte limit.
    let escaped = || {
        items
            .iter()
            .filter_map(|i| i.props.as_ref())
            .flat_map(|p| p.iter())
            .filter_map(|(_, v)| v.as_text())
            .any(|s| {
                memchr::memchr3(b'&', b'<', b'>', s.as_bytes()).is_some()
                    || memchr::memchr2(b'\'', b'"', s.as_bytes()).is_some()
            })
    };
    // A long scalar run fits as one mutation. Reserve the lower
    // threshold for the final trial with the optional edits attached.
    fields > MANY_ROWS
        || rows.map(extent).sum::<usize>() > MANY_ROWS
        || text
            > if grid_only {
                SemanticLimits::default().max_staged_bytes() / 2
            } else {
                LONG_TEXT
            }
        || (text > LONG_TEXT / 8 && escaped())
        || history(&mut items.iter()) > SemanticLimits::default().max_snapshot_bytes() / 4
}

/// About what a replay retains: every edit keeps the workbook and its sheet
/// before and after it. Consecutive plain cells share an edit, also with the
/// rows between them.
pub(super) fn history(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    // A longer stretch of cells between two rows splits the edit.
    const STRETCH: usize = 30;
    // A column command writes an element for each of its columns, but only its
    // own edit retains them so.
    const COLUMN: usize = 300;
    let (mut book, mut part, mut history) = (8 * 1024, 0, 0_usize);
    let (mut sheet, mut cells) = (0, 0);
    let mut joins = false;
    let mut rules = false;
    for item in items {
        let Some(props) = &item.props else { continue };
        let path = item.path.as_deref().or(item.parent.as_deref());
        let index = path.and_then(sheet_number).unwrap_or(0);
        if index != sheet {
            sheet = index;
            part = 0;
            rules = false;
        }
        let mut bytes = 0;
        let mut plain = props.len() == 1 && item.kind.is_none();
        for (key, value) in props.iter() {
            let key = key.as_str();
            plain &= matches!(key, "value" | "formula");
            // Plain cells take few edits, so their text needs no scan.
            let measure = if plain {
                |t: &str| 2 * t.len()
            } else {
                escaped_len
            };
            let text = value.as_text().map_or(0, measure);
            // The file has an element for each area or value of a list, and
            // each run of text states the whole font.
            bytes += if key == "merge" || key.starts_with("criteria") {
                let list = value.as_text().unwrap_or_default();
                text + 20 * list.bytes().filter(|b| *b == b',').count()
            } else if key == "runs" {
                16 * text
            } else {
                text
            };
        }
        let row = path.and_then(row_sheet).is_some();
        if !row {
            history = history.saturating_add((extent(item) - 1) * COLUMN);
        }
        bytes += match item.kind.as_deref() {
            _ if plain => 64,
            None if row => extent(item) * (24 + 16 * props.len()),
            None if path.is_some_and(|path| path.matches('/').count() == 2) => {
                128 + 16 * props.len()
            },
            Some("hyperlink") => 128 + 16 * props.len(),
            Some("table") => {
                let area = props
                    .get(Key::wire("ref"))
                    .and_then(crate::PropValue::as_text)
                    .and_then(|s| litchi_sheet::Rect::from_a1(s).ok());
                1024 + area.map_or(0, |r| 128 * r.columns() as usize)
            },
            // The cell has a shape too.
            Some("comment") => 1024,
            _ => 512 + 32 * props.len(),
        };
        book += bytes;
        part += bytes;
        // Classic additions on one sheet share their endpoints. A new
        // worksheet or a priority or extension edit ends that run.
        let classic = item.kind.as_deref() == Some("conditionalFormatting")
            && props.get(Key::wire("type")).is_some();
        if rules && classic {
            history = history.saturating_add(4 * bytes);
        } else if !joins || !(plain || row && cells < STRETCH) {
            history = history.saturating_add(2 * (book + part));
        }
        rules = classic;
        joins = plain || row;
        cells = if row { 0 } else { cells + 1 };
    }
    history
}

/// The length in XML, where a special character is at most eight bytes.
fn escaped_len(text: &str) -> usize {
    let special = |b: &u8| *b < b' ' || matches!(b, b'&' | b'<' | b'>' | b'"');
    text.len() + 7 * text.bytes().filter(special).count()
}
