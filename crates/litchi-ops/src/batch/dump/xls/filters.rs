//! Replay worksheet filters after the rows and pictures, but before protection.

use super::super::{ElementKind, Out, Props, replay_cost};
use crate::format::xls::Xls;
use crate::{Key, PropValue, transaction::SemanticLimits};

pub(in crate::batch::dump) fn emit(
    out: &mut Out,
    book: &Xls,
    filters: Vec<(usize, PropValue<'static>)>,
    source: usize,
) -> Vec<Option<litchi_xls::sheet_features::Area>> {
    let mut emitted = Vec::new();
    if filters.is_empty() {
        return emitted;
    }
    let start = out.items.len();
    let mut estimate = out.xls_runs.estimate.take();
    // Usually no filter or every filter fits. Ask before reading one: a full
    // dump needs no estimate either.
    let full = start >= SemanticLimits::default().max_operations();
    let (mut slots, mut budget, mut size) = if full {
        (0, 0, 0)
    } else {
        replay_cost::remaining(&out.items, source, 0, &mut estimate)
    };
    if full || budget < 2 * size + 4 * 1024 {
        for (sheet, _) in filters {
            out.skip_sheet_format(sheet, "XLS filter beyond replay limits");
        }
        return emitted;
    }
    let reader = book.owner().sheet_feature_reader().ok();
    let mut pictures = vec![0; filters.last().map_or(0, |f| f.0) + 1];
    let mut before = start;
    for (i, item) in out.items.iter().enumerate() {
        if item.kind.as_deref() == Some("picture") {
            if let Some(n) = item.parent.as_deref().and_then(|p| {
                p.strip_prefix("/sheet[")?
                    .strip_suffix(']')?
                    .parse::<usize>()
                    .ok()
            }) && let Some(count) = pictures.get_mut(n)
            {
                *count += 1;
            }
        } else if item.path.as_deref() == Some("/") || replay_cost::assigns(item, "protect") {
            before = before.min(i);
            slots = slots.saturating_sub(item.props.as_ref().map_or(0, Props::len));
        }
    }
    for (sheet, value) in filters {
        let Some((area, columns)) = reader
            .as_ref()
            .and_then(|r| r.worksheet(sheet - 1).ok())
            .and_then(|r| {
                let area = r
                    .features(litchi_xls::sheet_features::FeatureSet::AUTO_FILTER)
                    .ok()?
                    .auto_filter?
                    .area?;
                Some((area, r.filter_columns()))
            })
        else {
            out.skip_sheet_format(sheet, "unreadable XLS filter");
            continue;
        };
        let width = usize::from(area.last_column.saturating_sub(area.first_column)) + 1;
        let mut props = Props::new().with(Key::wire("range"), value);
        let mut growth = 1024 + width * 256;
        let mut skipped = false;
        let mut seen = [false; 256];
        for column in columns {
            if let Some(text) = crate::format::xls::filter_value(&column)
                && usize::from(column.index) < width
                && column.extension.is_none()
                && usize::from(column.index) < seen.len()
                && !std::mem::replace(&mut seen[usize::from(column.index)], true)
            {
                growth += 64 + text.len() * 2;
                props.push(Key::wire(format!("criteria{}", column.index)), text);
            } else {
                skipped = true;
            }
        }
        let cost = 2 * size + (2 * (start - before) + 4) * growth;
        if slots == 0
            || budget < cost
            || pictures[sheet] + width > 1023
            || area.first_row == u16::MAX
            || area.first_row > area.last_row
            || area.first_column > area.last_column
            || area.last_column > 255
        {
            out.skip_sheet_format(sheet, "XLS filter beyond replay limits");
            continue;
        }
        if skipped {
            out.skip_sheet_format(sheet, "unsupported XLS filter criteria");
        }
        if props.len() > 1 {
            // The rows already have the state of the source, which can
            // differ from what the criteria select.
            props.push(Key::wire("reapply"), false);
        }
        emitted.resize(sheet + 1, None);
        emitted[sheet] = Some(area);
        out.add(&format!("/sheet[{sheet}]"), ElementKind::AutoFilter, props);
        slots -= 1;
        budget -= cost;
        size += growth;
    }
    out.items[before..].rotate_left(start - before);
    emitted
}
