//! Commands for rows of the same layout.
use super::{BatchItem, Key, Omissions, Out, Props, ROWS, SemanticLimits, sheet_number};

/// Extend the last row command in place, even across cell assignments.
/// Each command expands into one staged dimension assignment per row.
#[derive(Default)]
pub(in crate::batch::dump) struct Rows {
    start: u32,
    end: u32,
    slot: usize,
}

impl Rows {
    pub(in crate::batch::dump) fn push(
        &mut self,
        out: &mut Out,
        sheet: usize,
        n: u32,
        props: Props<'static>,
    ) {
        let limit = SemanticLimits::default();
        // A row stages 64 bytes plus height, outline and two visibility flags.
        let max = limit
            .max_expanded_targets()
            .min(limit.max_staged_bytes() / 78);
        if self.start > 0
            && n == self.end + 1
            && ((n - self.start) as usize) < max
            && out.items[self.slot].props.as_ref() == Some(&props)
        {
            self.end = n;
            return;
        }
        self.finish(out, sheet);
        *self = Self {
            start: n,
            end: n,
            slot: out.items.len(),
        };
        out.set(&format!("/sheet[{sheet}]/row[{n}]"), props);
    }

    /// Complete the path of the last command.
    pub(in crate::batch::dump) fn finish(&self, out: &mut Out, sheet: usize) {
        if self.end > self.start {
            out.items[self.slot].path =
                Some(format!("/sheet[{sheet}]/{}:{}", self.start, self.end).into());
        }
    }
}

/// Shorten the row commands of each sheet to what can be published. A command
/// writes attributes for every row, and a worksheet has a limit for them.
#[cold]
pub(super) fn trim(items: &mut Vec<BatchItem<'static>>, skipped: &mut Omissions) {
    // The rest is for the root, the columns and the page settings.
    const ATTRIBUTES: usize = 250_000 - 1000;
    let sheet = |item: &BatchItem<'_>| {
        let path = item.path.as_deref().or(item.parent.as_deref());
        path.and_then(sheet_number)
    };
    let mut empty = false;
    for items in items.chunk_by_mut(|a, b| sheet(a) == sheet(b)) {
        let Some(sheet) = sheet(&items[0]) else {
            continue;
        };
        let mut left = ATTRIBUTES.saturating_sub(5 * items.len());
        for item in items {
            let (rows, Some(props)) = (extent(item), &item.props) else {
                continue;
            };
            let path = item.path.as_deref().filter(|_| rows > 1);
            let Some(start) = path.and_then(|path| {
                let first = path.rsplit_once('/')?.1.split_once(':')?.0;
                first.parse::<usize>().ok()
            }) else {
                continue;
            };
            // The number of the row, and the mark of an explicit height.
            let height = props.get(Key::wire("height")).is_some();
            let each = props.len() + 1 + usize::from(height);
            let count = rows.min(left / each);
            left -= count * each;
            if count < rows {
                skipped.count(sheet, ROWS, rows - count, &|| {
                    format!("/sheet[{sheet}]/row[{}]", start + count)
                });
                let end = start + count;
                item.path = Some(format!("/sheet[{sheet}]/{start}:{}", end - 1).into());
                if count == 0 {
                    item.props = None;
                    empty = true;
                }
            }
        }
    }
    if empty {
        items.retain(|item| item.props.is_some() || item.dump_version.is_some());
    }
}

/// The sheet of a command for one or several rows.
pub(super) fn row_sheet(path: &str) -> Option<usize> {
    let step = path.rsplit_once('/')?.1;
    let row = step.starts_with("row[") || step.as_bytes().first()?.is_ascii_digit();
    row.then(|| sheet_number(path)).flatten()
}

/// How many rows or columns a command assigns, one for any other command.
pub(super) fn extent(item: &BatchItem<'_>) -> usize {
    let number = |text: &str| {
        let column = || litchi_sheet::Column::from_a1(text).ok().map(|c| c.get());
        text.parse::<u32>().ok().or_else(column)
    };
    item.path
        .as_deref()
        .filter(|path| path.contains(':'))
        .and_then(|path| path.rsplit_once('/')?.1.split_once(':'))
        .and_then(|(first, last)| Some(number(last)?.checked_sub(number(first)?)? as usize + 1))
        .unwrap_or(1)
}
