//! XLSX dump planning for large runs of formatted text.

use super::{admit_properties_with_limits, check_range_area, per_target_charge};
use crate::transaction::SemanticLimits;
use crate::{BatchItem, Key, PropValue, Props};
use litchi_sheet::Cell;

type Item = BatchItem<'static>;

struct TextCell<'a> {
    sheet: &'a str,
    address: Cell,
    font: &'a [(Key<'static>, PropValue<'static>)],
    bytes: usize,
}

impl<'a> TextCell<'a> {
    fn read(item: &'a Item) -> Option<Self> {
        let (sheet, address) = item.path.as_deref()?.rsplit_once('/')?;
        let ((key, PropValue::Text(text)), font) = item.props.as_ref()?.as_slice().split_last()?
        else {
            return None;
        };
        // cell_item emits the value last. Formulas, merges and other
        // formatting must remain with their original command.
        if key.as_str() != "value"
            || font.is_empty()
            || !font.iter().all(|(k, _)| k.as_str().starts_with("font."))
        {
            return None;
        }
        Some(Self {
            sheet,
            address: Cell::from_a1(address).ok()?,
            font,
            bytes: text.len(),
        })
    }

    fn continues(&self, last: Cell, next: &Self) -> bool {
        let cell = next.address;
        self.sheet == next.sheet
            && self.font == next.font
            && ((self.address.row() == last.row()
                && last.row() == cell.row()
                && last.column().get() + 1 == cell.column().get())
                || (self.address.column() == last.column()
                    && last.column() == cell.column()
                    && last.row().get() + 1 == cell.row().get()))
    }
}

/// Formatting forces a separate snapshot per cell. Spend one spare command
/// on the costliest uniform range so the adjacent values can replay together.
pub(crate) fn group_text(items: &mut Vec<Item>, limits: &SemanticLimits) {
    let mut best = None;
    let mut start = 0;
    while start < items.len() {
        let Some(first) = TextCell::read(&items[start]) else {
            start += 1;
            continue;
        };
        let mut last = first.address;
        let mut bytes = first.bytes;
        let mut end = start + 1;
        while let Some(next) = items.get(end).and_then(TextCell::read) {
            if !first.continues(last, &next) {
                break;
            }
            bytes = bytes.saturating_add(next.bytes);
            last = next.address;
            end += 1;
        }
        // Estimate repeated text in the before and after images of both
        // the workbook and the native patch. Admission still uses the
        // actual snapshots and the caller's transaction limits.
        let weight = bytes.saturating_mul(end - start).saturating_mul(4);
        if end - start > 2
            && weight >= limits.max_snapshot_bytes()
            && best.as_ref().is_none_or(|(prior, _, _)| weight > *prior)
        {
            let font: Props<'_> = first.font.iter().cloned().collect();
            if admit_properties_with_limits(&font, limits)
                .and_then(|op| per_target_charge(&op, limits))
                .and_then(|charge| check_range_area(end - start, charge, limits))
                .is_ok()
            {
                let mut range = BatchItem::new("set");
                range.path = Some(format!("{}/{}:{last}", first.sheet, first.address).into());
                range.props = Some(font);
                best = Some((weight, start..end, range));
            }
        }
        start = end;
    }
    if let Some((_, run, range)) = best {
        for item in &mut items[run.clone()] {
            let props = item.props.take().expect("inspected text cell");
            let (key, value) = props.into_iter().next_back().expect("inspected cell value");
            item.props = Some(Props::new().with(key, value));
        }
        items.insert(run.start, range);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn text(path: &'static str) -> Item {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(
            Props::new()
                .with(Key::wire("font.bold"), true)
                .with(Key::wire("value"), path),
        );
        item
    }

    #[test]
    fn require_one_straight_run_with_no_gaps_or_changes_of_sheet() {
        let limits = SemanticLimits::builder()
            .max_snapshot_bytes(1)
            .unwrap()
            .build()
            .unwrap();
        let mut items = vec![
            text("/sheet[1]/A1"),
            text("/sheet[1]/B1"),
            text("/sheet[1]/A3"),
            text("/sheet[1]/A5"),
            text("/sheet[1]/A6"),
            text("/sheet[2]/A7"),
        ];
        let original = items.clone();
        group_text(&mut items, &limits);
        assert_eq!(items, original);
        items.extend([text("/sheet[2]/B7"), text("/sheet[2]/C7")]);
        group_text(&mut items, &limits);
        assert_eq!(&items[..5], &original[..5]);
        assert_eq!(items[5].path.as_deref(), Some("/sheet[2]/A7:C7"));
        for item in &items[6..] {
            let props = item.props.as_ref().unwrap();
            assert_eq!(props.len(), 1);
            assert_eq!(
                props.get(Key::wire("value")).unwrap().as_text(),
                item.path.as_deref()
            );
        }
    }
}
