//! Replace cached cells with verified classic arrays after ordering the
//! workbook. All candidates share a single trial in each batch mode.

use super::{BatchItem, Key, Out, Props, SemanticLimits, order, sheet_number};
use litchi_xlsx::{Address, Rect, formula::ResultRanges};

pub(in crate::batch::dump) type Array = (usize, Rect, String);

pub(in crate::batch::dump) fn finish(out: &mut Out, file: &crate::File) -> bool {
    let mut arrays = std::mem::take(&mut out.arrays);
    let kept = restore(out, file, &mut arrays);
    if !kept {
        for group in arrays.chunk_by(|a, b| a.0 == b.0) {
            out.skip_sheet_format(
                group[0].0,
                "array formulas, retaining available cached values",
            );
        }
    }
    kept
}

fn empty(item: &BatchItem<'_>) -> bool {
    item.command == "set" && item.props.as_ref().is_some_and(Props::is_empty)
}

fn restore(out: &mut Out, file: &crate::File, arrays: &mut [Array]) -> bool {
    let limits = SemanticLimits::default();
    let start = out.items.len();
    // A packed grid is already near a replay limit. Leave its cells intact.
    if start.saturating_add(arrays.len()) >= limits.max_operations()
        || out.items.iter().any(|i| i.kind.as_deref() == Some("cells"))
        || order::core_near(&out.items)
    {
        return false;
    }
    let mut step = BatchItem::new("set");
    step.path = Some("/sheet[1]/A1".into());
    step.props = Some(Props::new().with(Key::wire("arrayformula"), ""));
    let mut replay = out
        .items
        .iter()
        .chain(std::iter::repeat_n(&step, arrays.len()));
    if order::history(&mut replay) > limits.max_snapshot_bytes() / 4 {
        return false;
    }

    let mut sheets = Vec::new();
    for group in arrays.chunk_by_mut(|a, b| a.0 == b.0) {
        let Ok(ranges) = ResultRanges::new(group.iter().map(|a| a.1).collect()) else {
            return false;
        };
        sheets.push((group[0].0, ranges));
        #[cfg(feature = "eval")]
        producers_first(group);
    }
    // Save only the affected assignments. The normal replay can still
    // retain every value if a calculation, budget or protection check fails.
    let mut saved = Vec::new();
    for (i, item) in out.items.iter_mut().enumerate() {
        if let Some(path) = item.path.as_deref()
            && let Some(sheet) = sheet_number(path)
            && let Ok(index) = sheets.binary_search_by_key(&sheet, |v| v.0)
            && let Ok(at) = Address::from_a1(path.rsplit('/').next().unwrap_or_default())
            && sheets[index].1.containing(at).is_some()
            && let Some(props) = item.props.as_mut()
        {
            saved.push((i, props.clone()));
            props.retain(&mut |k, _| !matches!(k, "value" | "type" | "formula"));
        }
    }
    for (sheet, area, formula) in arrays.iter_mut() {
        out.set(
            &format!("/sheet[{sheet}]/{area}"),
            Props::new().with(Key::wire("arrayformula"), std::mem::take(formula)),
        );
    }
    if reproduces(file, &out.items, arrays) {
        out.items.retain(|item| !empty(item));
        return true;
    }
    out.items.truncate(start);
    for (i, props) in saved {
        out.items[i].props = Some(props);
    }
    false
}

/// Small dependency graphs can be ordered in place. The batch checks
/// readiness independently for cycles, unknown inputs and larger sets.
#[cfg(feature = "eval")]
fn producers_first(arrays: &mut [Array]) {
    use crate::calc::array::{inputs, overlap};
    if arrays.len() > 32 || arrays.len() < 2 {
        return;
    }
    let mut reads: Vec<_> = arrays
        .iter()
        .map(|(_, _, f)| inputs(f).unwrap_or_default())
        .collect();
    for i in 0..arrays.len() {
        let Some(ready) = (i..arrays.len()).find(|&k| {
            reads[k].iter().all(|input| {
                !arrays[i..]
                    .iter()
                    .any(|(_, output, _)| overlap(*input, *output))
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
fn reproduces(source: &crate::File, items: &[BatchItem<'static>], checks: &[Array]) -> bool {
    use crate::{BatchMode, File, ItemResult};
    let Ok(blank) = crate::create(litchi_core::FileFormat::Xlsx) else {
        return false;
    };
    let File::Xlsx(original) = source else {
        return false;
    };
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let Ok(commit) = blank.batch(items.iter().filter(|item| !empty(item)), mode) else {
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
