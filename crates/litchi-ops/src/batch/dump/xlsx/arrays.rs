//! Replay each array once, after its inputs and the individual cell formats.

use super::{Key, Out, Props, SemanticLimits, order};
use litchi_xlsx::{Address, formula::ResultRanges};

pub(in crate::batch::dump) fn finish(out: &mut Out, start: usize, sheet: usize) {
    let areas = std::mem::take(&mut out.arrays);
    if std::mem::take(&mut out.omitted_arrays) {
        out.skip_sheet_format(
            sheet,
            "dynamic or unsupported array ranges, retaining individual cells",
        );
    }
    let limits = SemanticLimits::default();
    let too_large = areas.iter().any(|r| {
        u64::from(r.rows()) * u64::from(r.columns()) > limits.max_expanded_targets() as u64
    });
    let cells = &out.items[start..];
    if too_large
        || cells.len().saturating_add(areas.len()) >= limits.max_operations()
        || order::near_limit(cells)
    {
        out.skip_sheet_format(sheet, "array formula ranges");
        return;
    }
    let Ok(ranges) = ResultRanges::new(areas) else {
        out.skip_sheet_format(sheet, "overlapping array formula ranges");
        return;
    };
    let mut arrays = Vec::new();
    let mut write = start;
    for i in start..out.items.len() {
        let item = &mut out.items[i];
        let at = item
            .path
            .as_deref()
            .and_then(|path| Address::from_a1(path.rsplit('/').next()?).ok());
        if let Some(at) = at
            && let Some(area) = ranges.containing(at)
            && let Some(props) = item.props.as_mut()
        {
            if area.start() == at {
                if let Some(formula) = props.get(Key::wire("formula")) {
                    arrays.push((area, formula.clone()));
                    props.retain(&mut |k, _| k != "formula");
                }
            } else {
                props.retain(&mut |k, _| !matches!(k, "value" | "type"));
            }
            if props.is_empty() {
                continue;
            }
        }
        out.items.swap(i, write);
        write += 1;
    }
    out.items.truncate(write);
    for (area, formula) in arrays {
        out.set(
            &format!("/sheet[{sheet}]/{area}"),
            Props::new().with(Key::wire("arrayformula"), formula),
        );
    }
}
