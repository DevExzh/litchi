//! XLSX calculation replay and formatted text runs.

use super::{admit_properties_with_limits, check_range_area, per_target_charge};
use crate::transaction::SemanticLimits;
use crate::{BatchItem, Code, Error, Key, PropValue, Props};
use litchi_sheet::Cell;
use std::ops::Range;

mod budget;
mod cells;

/// Use the block writer's native staging charge plus the wire fields
/// qualified by their address. An unadmitted cell gets a block of its own.
pub(crate) fn block_charge(at: &str, props: &Props<'_>, limits: &SemanticLimits) -> usize {
    let Ok(charge) =
        admit_properties_with_limits(props, limits).and_then(|op| per_target_charge(&op, limits))
    else {
        return usize::MAX;
    };
    props.iter().fold(charge, |size, (key, v)| {
        size.saturating_add(
            at.len()
                + 1
                + key.as_str().len()
                + size_of_val(&(key, v))
                + v.as_text().map_or(0, str::len),
        )
    })
}

pub(crate) fn unknown_cell_key(key: &str) -> Option<Error> {
    let (at, field) = key.split_once('.')?;
    Cell::from_a1(at).ok()?;
    super::CELL_WRITE_TABLE
        .resolve(field)
        .err()
        .map(|e| e.with_property_wire(key))
}

/// Ignore quoted text and structured references when checking for a
/// workbook prefix that has no corresponding external relationship.
fn external_reference(text: &str) -> bool {
    if !text.contains('[') || !text.contains('!') {
        return false;
    }
    for part in text.split('"').step_by(2) {
        let mut quoted = false;
        let mut book = false;
        for ch in part.chars() {
            match ch {
                '\'' => quoted = !quoted,
                ']' => book = true,
                '!' if book && !quoted => return true,
                ',' | ';' | '(' | ')' | '+' | '-' | '*' | '/' | '&' | '=' | ' ' | '<' | '>'
                | '^'
                    if !quoted =>
                {
                    book = false
                },
                _ => {},
            }
        }
    }
    false
}

type Item = BatchItem<'static>;

/// Share the final workbook command whenever one already exists. A
/// standalone iteration or precision command always precedes growing cells.
pub(crate) fn plan_calculation(
    items: &mut Vec<Item>,
    start: usize,
    trailing: &mut Props<'static>,
    mut calculation: Props<'static>,
) -> Option<Error> {
    let limits = SemanticLimits::default();
    let limit = limits.max_operations();
    let existing = !trailing.is_empty() || calculation.get(Key::wire("calc.mode")).is_some();
    let needs_command = existing || !calculation.is_empty();
    if items.len() > limit || (items.len() == limit && needs_command) {
        remove_default_rename(items, start);
    }
    if items.len() >= limit {
        if existing {
            trailing.extend(calculation);
        } else if !calculation.is_empty() && items.len() == limit {
            return Some(Error::new(
                Code::UnsupportedProperty,
                "dump skipped calculation settings at the batch item limit",
            ));
        }
        return None;
    }

    let mut warning = None;
    let room = items.len() + usize::from(needs_command) < limit;
    if let Some(cost) = budget::project(&items[start..], trailing, &calculation) {
        let available = limits.max_snapshot_bytes();
        if cost.baseline > available {
            // This plan was already too large without the optional keys.
            // A shared range may rescue it even with no calculation settings.
            if room {
                group_text(items, &limits);
            }
        } else if cost.total(&calculation) > available
            && !(room && group_text(items, &limits).is_some())
        {
            let omitted = cost.retain(&mut calculation, available);
            warning = Some(Error::new(
                Code::UnsupportedProperty,
                format!(
                    "dump skipped calculation settings at the replay snapshot limit ({omitted})"
                ),
            ));
        }
    }
    // Placement is independent of whether the estimate covers these edits.
    // A new trailing command would retain the entire populated workbook twice.
    if existing {
        trailing.extend(calculation);
    } else if !calculation.is_empty() {
        let mut command = Item::new("set");
        command.path = Some("/".into());
        command.props = Some(calculation);
        items.insert(start, command);
    }
    warning
}

/// Sheet1 already exists on a blank workbook. Reclaim this command at
/// the limit, including when a skipped setting is absent on the next dump.
#[cold]
pub(crate) fn remove_default_rename(items: &mut Vec<Item>, start: usize) -> Option<Item> {
    let item = items.get(start)?;
    let props = item.props.as_ref()?;
    (item.path.as_deref() == Some("/sheet[1]")
        && props.len() == 1
        && matches!(props.get(Key::wire("name")), Some(PropValue::Text(name)) if name == "Sheet1"))
    .then(|| items.remove(start))
}

struct TextCell<'a> {
    sheet: &'a str,
    address: Cell,
    font: &'a [(Key<'static>, PropValue<'static>)],
    text: &'a str,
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
            text,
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
        let mut bytes = first.text.len();
        let mut end = start + 1;
        while let Some(next) = items.get(end).and_then(TextCell::read) {
            if !first.continues(last, &next) {
                break;
            }
            bytes = bytes.saturating_add(next.text.len());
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

/// Replay starts with an empty external-link catalog. Keep structured
/// references and bracketed text literals in ordinary formulas.
pub(crate) fn external(formula: &str) -> bool {
    use litchi_sheet::formula::{Expr, Function, SheetScope, text};
    if !formula.contains('[') {
        return false;
    }
    // Some producers retain a quoted file name instead of a numeric
    // external index. The formula parser treats those as local sheets.
    if formula.contains('\'') && external_reference(formula) {
        return true;
    }
    let Ok(expr) = text::parse(formula) else {
        // Even malformed formulas can contain link indexes. Ignore
        // bracketed literals and ordinary structured table references.
        let mut quoted = false;
        for (i, b) in formula.bytes().enumerate() {
            if b == b'"' {
                quoted = !quoted;
            }
            if !quoted
                && b == b'['
                && let Some((id, tail)) = formula[i + 1..].split_once(']')
                && !id.is_empty()
                && id.bytes().all(|c| c.is_ascii_digit())
                && tail.contains('!')
            {
                return true;
            }
        }
        return false;
    };
    let mut external = false;
    expr.walk(&mut |node| {
        let scope = match node {
            Expr::Reference(r) => &r.scope,
            Expr::Name(n) | Expr::Call(Function::Custom(n), _) => &n.scope,
            _ => return,
        };
        external |= matches!(scope, SheetScope::External { .. });
    });
    external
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
