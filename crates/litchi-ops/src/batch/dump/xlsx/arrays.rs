//! Replay each array once, after its inputs and the individual cell formats.

use super::{BatchItem, Key, Out, Props, SemanticLimits, order};
use litchi_xlsx::{Address, formula::ResultRanges};

pub(in crate::batch::dump) fn finish(out: &mut Out, start: usize, sheet: usize) {
    let areas = std::mem::take(&mut out.arrays);
    let omitted = std::mem::take(&mut out.omitted_arrays);
    if out.array_checks.is_none() || omitted {
        out.skip_sheet_format(
            sheet,
            "dynamic or unsupported array ranges, retaining individual cells",
        );
    }
    if areas.is_empty() || out.array_checks.is_none() {
        return;
    }
    let limits = SemanticLimits::default();
    let cells = &out.items[start..];
    // Unlike ordinary contiguous cells, each array retains a whole sheet
    // edit. Estimate those steps before dropping any cached followers.
    let mut step = BatchItem::new("set");
    step.path = Some(format!("/sheet[{sheet}]/A1").into());
    step.props = Some(Props::new().with(Key::wire("arrayformula"), ""));
    let mut replay = cells.iter().chain(std::iter::repeat_n(&step, areas.len()));
    if out.items.len().saturating_add(areas.len()) >= limits.max_operations()
        || order::near_limit(cells)
        || order::history(&mut replay) > limits.max_snapshot_bytes() / 4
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
    #[cfg(feature = "eval")]
    producers_first(&mut arrays);
    for (area, formula) in arrays {
        if let Some(checks) = &mut out.array_checks {
            checks.push((sheet, area));
        }
        out.set(
            &format!("/sheet[{sheet}]/{area}"),
            Props::new().with(Key::wire("arrayformula"), formula),
        );
    }
}

/// Small dependency graphs can be ordered in place. The batch checks
/// readiness independently for cycles, unknown inputs and larger sets.
#[cfg(feature = "eval")]
fn producers_first(arrays: &mut [(litchi_xlsx::Rect, crate::PropValue<'static>)]) {
    use crate::calc::array::{inputs, overlap};
    if arrays.len() > 32 || arrays.len() < 2 {
        return;
    }
    let mut reads: Vec<_> = arrays
        .iter()
        .map(|(_, f)| f.as_text().and_then(inputs).unwrap_or_default())
        .collect();
    for i in 0..arrays.len() {
        let Some(ready) = (i..arrays.len()).find(|&k| {
            reads[k].iter().all(|input| {
                !arrays[i..]
                    .iter()
                    .any(|(output, _)| overlap(*input, *output))
            })
        }) else {
            break;
        };
        arrays.swap(i, ready);
        reads.swap(i, ready);
    }
}

/// Shape alone does not prove that the engine can produce the stored
/// values. Try the actual commands once per mode before discarding them.
pub(in crate::batch::dump) fn reproduces(
    source: &crate::File,
    items: &[BatchItem<'static>],
    checks: &[(usize, litchi_xlsx::Rect)],
) -> bool {
    use crate::{BatchMode, File, ItemResult};
    let Ok(blank) = crate::create(litchi_core::FileFormat::Xlsx) else {
        return false;
    };
    let File::Xlsx(original) = source else {
        return false;
    };
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let Ok(commit) = blank.batch(items, mode) else {
            return false;
        };
        let File::Xlsx(copy) = commit.file() else {
            return false;
        };
        if commit
            .value()
            .iter()
            .any(|v| matches!(v, ItemResult::Failed(_)))
            || !original.same_array_values(copy, checks).unwrap_or(false)
            || commit.file().publish(&mut std::io::sink()).is_err()
        {
            return false;
        }
    }
    true
}
