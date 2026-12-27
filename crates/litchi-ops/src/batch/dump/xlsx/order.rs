//! The place of each command in a replay, and how much it can retain.
use super::{BatchItem, Key, Label, SemanticLimits, extent, row_sheet, sheet_number};
use super::{COLUMNS, NAMES, PROTECTION};

/// Bring `items` into the order of their replay. Those from `required` on are
/// the optional ones, whose labels follow the `rows` labels of the row
/// commands. A formula waits for the last tab on which it depends.
pub(super) fn arrange(
    items: &mut [BatchItem<'static>],
    required: usize,
    rows: usize,
    labels: &[Label],
    used: &[bool],
    core: bool,
) -> (Vec<u32>, bool) {
    const LONG_BAND: usize = 500;
    let optional = &labels[rows..];
    let mut delay = Vec::new();
    let (slots, ready) = slots(items, required, optional, &mut delay, core);
    let has_names = optional.iter().any(|l| l.what == NAMES);
    let first =
        core && (has_names || slots.len() > 2 && items[..required].iter().any(refers_to_sheet));
    let tab_count = slots.len();
    let mut moved = false;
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
            keys.push((if first { 0 } else { part }, slots[tab], tab));
            continue;
        }
        if i <= slots[1] {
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
        moved |= part > 2;
        keys.push((part, i, usize::MAX));
    }
    for (i, at) in delay {
        keys[i].1 = at;
        moved = true;
    }
    for (i, label) in optional.iter().enumerate() {
        tags[required + i] = (rows + i + 1) as u32;
        keys.push(match label.what {
            NAMES if core => (1, i, 0),
            NAMES => {
                let sheet = ready.get(i).copied().unwrap_or(1);
                let unused = label.name.is_none_or(|n| used.get(n) != Some(&true));
                (
                    2,
                    slots[sheet],
                    tab_count + (1 + usize::from(unused)) * optional.len() + i,
                )
            },
            super::AREA | super::TITLES if has_names && !core => (
                2,
                slots.get(label.sheet).copied().unwrap_or(0),
                tab_count + i,
            ),
            // Columns are cheaper before the grid has grown.
            COLUMNS => (
                2,
                slots.get(label.sheet).copied().unwrap_or(0),
                tab_count + i,
            ),
            // Protection follows every edit of its sheet.
            PROTECTION => (4, i, 0),
            _ => (2, required + i, 0),
        });
    }
    let mut from: Vec<_> = (0..items.len()).collect();
    from.sort_by_key(|&i| keys[i]);
    permute(items, &mut tags, from);
    (tags, moved)
}

pub(super) fn permute(items: &mut [BatchItem<'static>], tags: &mut [u32], mut from: Vec<usize>) {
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
}

/// The original slots of the tabs and the earliest tab on which each
/// declaration is legal. A forward reference delays its cell or block,
/// leaving every other sheet interleaved with its own cells.
fn slots(
    items: &[BatchItem<'_>],
    required: usize,
    labels: &[Label],
    delay: &mut Vec<(usize, usize)>,
    core: bool,
) -> (Vec<usize>, Vec<usize>) {
    use litchi_sheet::formula::{Expr, SheetScope, text};
    use std::collections::HashMap;

    let mut tabs = vec![0, 0];
    let mut sheets = HashMap::new();
    for (i, item) in items[..required].iter().enumerate() {
        let number = if item.kind.as_deref() == Some("sheet") {
            tabs.push(i);
            tabs.len() - 1
        } else if item.path.as_deref() == Some("/sheet[1]") {
            1
        } else {
            continue;
        };
        if let Some(name) = item
            .props
            .as_ref()
            .and_then(|p| p.get(Key::wire("name")))
            .and_then(crate::PropValue::as_text)
        {
            tabs[number] = i;
            if !core {
                sheets.insert(name.to_uppercase(), number);
            }
        }
    }
    if core || tabs.len() == 2 {
        return (tabs, Vec::new());
    }
    sheets.entry("SHEET1".to_owned()).or_insert(1);
    let tab = |s: &str| sheets.get(&s.to_uppercase()).copied().unwrap_or(1);
    let mut names = HashMap::new();
    let mut ready = vec![1; labels.len()];
    let need = |scope: usize, formula: &str, names: &HashMap<(usize, String), usize>| {
        let mut last = 1;
        if (!names.is_empty() || formula.contains('!'))
            && let Ok(expr) = text::parse(formula)
        {
            expr.walk(&mut |expr| {
                let target = match expr {
                    Expr::Reference(r) => &r.scope,
                    Expr::Name(n) => {
                        let local = match &n.scope {
                            SheetScope::Sheet(s) => tab(s),
                            _ => scope,
                        };
                        let key = n.name.to_uppercase();
                        if let Some(&n) = names
                            .get(&(local, key.clone()))
                            .or_else(|| names.get(&(0, key)))
                        {
                            last = last.max(n);
                        }
                        &n.scope
                    },
                    _ => return,
                };
                last = last.max(match target {
                    SheetScope::Sheet(s) => tab(s),
                    SheetScope::Span(a, b) => tab(a).max(tab(b)),
                    _ => 1,
                });
            });
        }
        last
    };
    // The name reader has already put aliases after their targets.
    for (i, label) in labels.iter().enumerate().filter(|(_, l)| l.what == NAMES) {
        let Some(props) = &items[required + i].props else {
            continue;
        };
        let field = |k| {
            props
                .get(Key::wire(k))
                .and_then(crate::PropValue::as_text)
                .unwrap_or_default()
        };
        ready[i] = label
            .sheet
            .max(need(label.sheet.max(1), field("ref"), &names))
            .min(tabs.len() - 1);
        names.insert((label.sheet, field("name").to_uppercase()), ready[i]);
    }
    // Rules and validations follow the grid, when every tab already exists.
    for (i, item) in items[..required].iter().enumerate() {
        let Some(sheet) = item.path.as_deref().and_then(sheet_number) else {
            continue;
        };
        let Some(props) = &item.props else { continue };
        let mut at = i;
        for (key, value) in props.iter() {
            if (key.as_str() == "formula" || key.as_str().ends_with(".formula"))
                && let Some(formula) = value.as_text()
            {
                at = at.max(tabs[need(sheet, formula, &names)]);
            }
        }
        if at > i {
            delay.push((i, at));
        }
    }
    (tabs, ready)
}

fn refers_to_sheet(item: &BatchItem<'_>) -> bool {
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
pub(super) fn core_near(items: &[BatchItem<'static>]) -> bool {
    const MANY_ROWS: usize = 30_000;
    const LONG_TEXT: usize = 4 * 1024 * 1024;
    let rows = items.iter().filter(|item| {
        let path = item.path.as_deref();
        path.is_some_and(|path| path.contains(':') && row_sheet(path).is_some())
    });
    let text = items.iter().flat_map(|item| item.props.iter());
    let text = text.flat_map(|props| props.iter());
    rows.map(extent).sum::<usize>() > MANY_ROWS
        || text
            .map(|(_, v)| v.as_text().map_or(0, str::len))
            .sum::<usize>()
            > LONG_TEXT
        || core_history(&mut items.iter()) > SemanticLimits::default().max_snapshot_bytes() / 4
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
    measure(items, false)
}
pub(super) fn core_history(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    measure(items, true)
}
fn measure(items: &mut dyn Iterator<Item = &BatchItem<'static>>, core: bool) -> usize {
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
            Some("table") if !core => {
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
        let classic = !core
            && item.kind.as_deref() == Some("conditionalFormatting")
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
