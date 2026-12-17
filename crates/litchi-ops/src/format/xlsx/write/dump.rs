//! XLSX calculation replay and formatted text runs.

use super::{admit_properties_with_limits, check_range_area, per_target_charge};
use crate::transaction::SemanticLimits;
use crate::{BatchItem, BatchMode, Code, Error, File, Key, PropValue, Props};
use litchi_core::FileFormat;
use litchi_sheet::Cell;
use std::ops::Range;

type Item = BatchItem<'static>;

/// Add calculation settings to the existing trailing workbook command.
/// Only a standalone calculation command can run before the sheet catalog
/// is built. Leave the original settings in `trailing` on fallback.
pub(crate) fn plan_calculation(
    items: &mut Vec<Item>,
    start: usize,
    trailing: &mut Props<'static>,
    calculation: Props<'static>,
) -> Option<Error> {
    let limits = SemanticLimits::default();
    let early = trailing.is_empty();
    let limit = limits.max_operations();
    let needs_command = !early || !calculation.is_empty();
    let rename = if items.len() > limit || (items.len() == limit && needs_command) {
        remove_default_rename(items, start)
    } else {
        None
    };
    if calculation.is_empty() {
        return None;
    }
    let mode = calculation.get(Key::wire("calc.mode")).is_some();
    let has_optional = calculation.len() > usize::from(mode);
    if items.len() >= limit {
        if !early || mode {
            trailing.extend(calculation);
            return None;
        }
        return Some(Error::new(
            Code::UnsupportedProperty,
            "dump skipped calculation settings at the batch item limit",
        ));
    }
    if !early && !has_optional {
        // The existing mode shares the same command and charge as before.
        trailing.extend(calculation);
        return None;
    }

    // The workbook payload grows during replay and some cells share a
    // native edit. Check the entire proposed order against the real atomic
    // replay budget, including the charge for the final property patch.
    let index = if early { start } else { items.len() };
    let mut command = Item::new("set");
    command.path = Some("/".into());
    let mut props = std::mem::take(trailing);
    props.extend(calculation);
    command.props = Some(props);
    items.insert(index, command);
    let blank = crate::create(FileFormat::Xlsx).ok()?;
    if !blank
        .batch(items.iter(), BatchMode::Atomic)
        .is_err_and(|error| error.code() == Code::LimitExceeded)
        || retry_grouped(&blank, items, &limits)
    {
        return None;
    }

    // Restore the original dump including calc.mode. Only the optional
    // iteration and precision keys may be dropped to recover capacity.
    *trailing = items
        .remove(index)
        .props
        .expect("workbook assignments")
        .into_iter()
        .filter(|(key, _)| !key.as_str().starts_with("calc.") || key.as_str() == "calc.mode")
        .collect();
    if trailing.is_empty()
        && let Some(rename) = rename
    {
        items.insert(start, rename);
    }
    has_optional.then(|| {
        Error::new(
            Code::UnsupportedProperty,
            "dump skipped iteration and precision settings at the replay snapshot limit",
        )
    })
}

/// Sheet1 already exists on a blank workbook. Reclaim this command at
/// the limit, including when a skipped setting is absent on the next dump.
#[cold]
fn remove_default_rename(items: &mut Vec<Item>, start: usize) -> Option<Item> {
    let item = items.get(start)?;
    let props = item.props.as_ref()?;
    (item.path.as_deref() == Some("/sheet[1]")
        && props.len() == 1
        && matches!(props.get(Key::wire("name")), Some(PropValue::Text(name)) if name == "Sheet1"))
    .then(|| items.remove(start))
}

/// Keep ordinary cell commands and XML attribute order whenever they fit.
/// A failed range retry must leave the original commands intact.
#[cold]
fn retry_grouped(blank: &File, items: &mut Vec<Item>, limits: &SemanticLimits) -> bool {
    if items.len() >= limits.max_operations() {
        return false;
    }
    let Some(run) = group_text(items, limits) else {
        return false;
    };
    if blank.batch(items.iter(), BatchMode::Atomic).is_ok() {
        return true;
    }
    let font = items.remove(run.start).props.expect("range font");
    for item in &mut items[run] {
        let mut props = font.clone();
        props.extend(item.props.take().expect("grouped text value"));
        item.props = Some(props);
    }
    false
}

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
fn group_text(items: &mut Vec<Item>, limits: &SemanticLimits) -> Option<Range<usize>> {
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
        return Some(run);
    }
    None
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
        assert_eq!(group_text(&mut items, &limits), None);
        assert_eq!(items, original);
        items.extend([text("/sheet[2]/B7"), text("/sheet[2]/C7")]);
        assert_eq!(group_text(&mut items, &limits), Some(5..8));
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
