//! Preserve the cells when individual formatted sets would retain a copy
//! of the worksheet for every change, or exhaust the command count.
use super::{BatchItem, Key, Out, Props, SemanticLimits};
use super::{order, row_sheet, trial};
use litchi_sheet::Cell;

fn cell(path: Option<&str>) -> Option<(&str, &str)> {
    let (sheet, at) = path?.rsplit_once('/')?;
    Cell::from_a1(at).ok()?;
    Some((sheet, at))
}

/// When plain assignments do not replay, try a single native edit per
/// block instead. Only the transaction's staging and target limits affect
/// block boundaries. The batch trial decides whether the result fits.
pub(super) fn prepare(
    out: &mut Out,
    extra: usize,
    styles: &mut Vec<BatchItem<'static>>,
) -> Option<usize> {
    let limit = SemanticLimits::default().max_operations();
    let crowded = out.items.len() + extra > limit;
    if !crowded && !order::near_limit(&out.items, true) {
        return None;
    }
    if !out.items.iter().any(|i| cell(i.path.as_deref()).is_some()) {
        return out
            .items
            .iter()
            .any(|i| i.kind.as_deref() == Some("sheet"))
            .then_some(0);
    }
    if !crowded && trial::accepts(out.format, &out.items) {
        return None;
    }
    pack(out);
    if !order::near_limit(&out.items, true) || trial::accepts(out.format, &out.items) {
        return None;
    }
    separate_styles(out, styles);
    if !styles.is_empty() && trial::accepts(out.format, &out.items) {
        return None;
    }
    // If the cells alone still fail, keep the original scalar command
    // prefix whenever it replays, and let settle rank the remaining blocks.
    Some(prefix(out, limit - 1))
}

fn separate_styles(out: &mut Out, styles: &mut Vec<BatchItem<'static>>) {
    // Keep values before formatting, even within a block. Give the
    // original style assignments their own places in the trial instead
    // of discarding all of them on the first publication failure.
    out.items.retain_mut(|item| {
        if item.kind.as_deref() != Some("cells") {
            return true;
        }
        let Some(props) = &mut item.props else {
            return false;
        };
        let mut format = Props::new();
        for (k, v) in std::mem::take(props) {
            let key = k.as_str();
            if key.ends_with(".value") || key.ends_with(".formula") || key.ends_with(".type") {
                props.push(k, v);
            } else {
                format.push(k, v);
            }
        }
        if !format.is_empty() {
            let mut block = BatchItem::new("import");
            block.kind = Some("cells".into());
            block.path = item.path.clone();
            block.props = Some(format);
            styles.push(block);
        }
        !props.is_empty()
    });
}

/// Split a refused block only between complete cells. Avoid a single
/// all-or-nothing item even for a very large shared string expanded often.
#[cold]
fn prefix(out: &mut Out, limit: usize) -> usize {
    let total = out
        .items
        .iter()
        .filter(|i| i.kind.as_deref() == Some("cells"))
        .map(count)
        .sum::<usize>();
    let mut kept = 0;
    let mut end = 0;
    for item in std::mem::take(&mut out.items) {
        if item.kind.as_deref() != Some("cells") {
            out.items.push(item);
            continue;
        }
        let mut fields = Props::new();
        let flush = |out: &mut Out, fields: &mut Props<'static>| {
            let mut part = BatchItem::new("import");
            part.path = item.path.clone();
            part.kind = Some("cells".into());
            part.props = Some(std::mem::take(fields));
            out.items.push(part);
        };
        let Some(props) = item.props else { continue };
        let step = if total <= limit {
            total.div_ceil(8).max(1)
        } else {
            limit
        };
        let mut n = 0;
        for (key, value) in props {
            let Some((at, _)) = key.as_str().split_once('.') else {
                continue;
            };
            let previous = fields
                .as_slice()
                .last()
                .and_then(|(k, _)| k.as_str().split_once('.'))
                .map(|(addr, _)| addr);
            if previous != Some(at) {
                if n > 0 && (kept == limit || n == step || (total <= limit && kept == 1)) {
                    flush(out, &mut fields);
                    n = 0;
                }
                if kept == limit || (total <= limit && kept == 1) {
                    end = out.items.len();
                }
                kept += 1;
                n += 1;
            }
            fields.push(key, value);
        }
        if n > 0 {
            flush(out, &mut fields);
        }
    }
    if end > 0 && trial::accepts(out.format, &out.items[..end]) {
        out.items[..end]
            .iter()
            .filter(|i| i.kind.as_deref() == Some("cells"))
            .count()
    } else {
        0
    }
}

pub(super) fn count(item: &BatchItem<'_>) -> usize {
    fn address(key: &str) -> &str {
        key.split_once('.').map_or(key, |(at, _)| at)
    }
    item.props.as_ref().map_or(0, |p| {
        p.as_slice()
            .chunk_by(|a, b| address(a.0.as_str()) == address(b.0.as_str()))
            .count()
    })
}

pub(super) fn empty(item: &BatchItem<'_>) -> bool {
    item.props
        .as_ref()
        .and_then(|p| p.get(Key::wire("value")))
        .and_then(crate::PropValue::as_text)
        == Some("")
}

// Keep row settings adjacent so they share the row writer. Never split
// one cell across blocks or move it past a non-row command.
#[cold]
pub(super) fn pack(out: &mut Out) {
    let mut blocks: Vec<BatchItem<'static>> = Vec::new();
    let limits = SemanticLimits::default();
    let mut remaining = 0;
    let mut targets = 0;
    for item in std::mem::take(&mut out.items) {
        let Some((sheet, at)) = cell(item.path.as_deref()) else {
            if item.path.as_deref().and_then(row_sheet).is_none() {
                out.items.append(&mut blocks);
            }
            out.items.push(item);
            continue;
        };
        let Some(props) = item.props else { continue };
        if props.is_empty() {
            continue;
        }
        let cost = crate::format::xlsx::write::dump::block_charge(at, &props, &limits);
        if cost > remaining
            || targets == limits.max_expanded_targets()
            || blocks
                .last()
                .is_none_or(|b| b.path.as_deref() != Some(sheet))
        {
            let mut block = BatchItem::new("import");
            block.kind = Some("cells".into());
            block.path = Some(sheet.to_owned().into());
            blocks.push(block);
            remaining = limits.max_staged_bytes();
            targets = 0;
        }
        let block = blocks.last_mut().expect("started a worksheet block");
        let fields = block.props.get_or_insert_with(Props::new);
        for (k, v) in props {
            fields.push(Key::wire(format!("{at}.{}", k.as_str())), v);
        }
        targets += 1;
        remaining = remaining.saturating_sub(cost);
    }
    out.items.append(&mut blocks);
}

#[cfg(test)]
#[test]
fn dependency_ranks_precede_unreferenced_items_and_rule_updates() {
    use super::{AREA, CACHES, Label, NAMES, RULES, TABLES, TITLES, rank};
    let label = |what, name| Label {
        sheet: 1,
        what,
        name,
    };
    let mut labels = vec![
        label(AREA, Some(0)),
        label(TITLES, Some(1)),
        label(NAMES, Some(2)),
        label(TABLES, None),
        label(TABLES, None),
        label(RULES, None),
        label(RULES, None),
    ];
    let mut items = vec![BatchItem::default(); labels.len() + 1];
    for (idx, name) in [(3, "Unused"), (4, "Sales")] {
        items[idx].kind = Some("table".into());
        items[idx].props = Some(Props::new().with(Key::wire("name"), name));
    }
    items[7].path = Some("/sheet[1]/A1".into());
    items[7].props = Some(Props::new().with(Key::wire("value"), ""));
    let (ranks, by_rank) = rank(
        &items,
        vec![1, 2, 3, 4, 5, 6, 7, 0],
        &mut labels,
        &[false, true, true],
        &["SALES".to_owned()].into(),
        None,
    );
    assert!(ranks[1] < ranks[2] && ranks[2] < ranks[0]);
    assert!(ranks[4] < ranks[3] && ranks[3] < ranks[5] && ranks[5] < ranks[6]);
    assert_eq!(labels[by_rank[ranks[7] as usize - 1]].what, CACHES);
    assert!(ranks[2] < ranks[7] && ranks[7] < ranks[5]);
}

#[cfg(test)]
#[test]
fn retrying_without_formatting_keeps_the_cell_type_and_value_together() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    let mut block = BatchItem::new("import");
    block.kind = Some("cells".into());
    block.path = Some("/sheet[1]".into());
    block.props = Some(Props::from_wire([
        ("A1.font.bold", "true"),
        ("A1.type", "error"),
        ("A1.value", "#N/A"),
        ("B1.formula", "ISERROR(A1)"),
        ("B1.font.italic", "true"),
    ]));
    out.items.push(block);
    let mut styles = Vec::new();
    separate_styles(&mut out, &mut styles);
    assert_eq!(styles.len(), 1);
    assert_eq!(count(&styles[0]), 2);
    assert_eq!(styles[0].props.as_ref().unwrap().len(), 2);
    let body = out.items.last().unwrap().props.as_ref().unwrap();
    assert!(body.get(Key::wire("A1.type")).is_some());
    assert!(body.get(Key::wire("A1.value")).is_some());
    assert!(body.get(Key::wire("B1.formula")).is_some());
}

#[cfg(test)]
#[test]
fn a_verified_cell_prefix_requires_only_its_own_tabs() {
    use super::rank;
    let mut items = vec![
        BatchItem::new("add"),
        BatchItem::new("add"),
        BatchItem::new("import"),
    ];
    items[0].kind = Some("sheet".into());
    items[1].kind = Some("sheet".into());
    items[2].kind = Some("cells".into());
    items[2].path = Some("/sheet[2]".into());
    let (ranks, _) = rank(
        &items,
        vec![0; 3],
        &mut Vec::new(),
        &[],
        &Default::default(),
        Some(1),
    );
    assert_eq!(ranks, [0, 1, 0]);
}

#[cfg(test)]
#[test]
fn trial_distinguishes_single_runs_from_separate_edits() {
    use super::super::ElementKind;
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    for row in 1..=200 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new().with(Key::wire("value"), "x".repeat(25_000)),
        );
    }
    assert!(!order::near_limit(&out.items, true));
    assert!(order::near_limit(&out.items, false));
    out.items.clear();
    for _ in 0..500 {
        out.add(
            "/sheet[1]",
            ElementKind::ConditionalFormatting,
            Props::from_wire([("type", "formula"), ("ref", "A1"), ("formula", "A1>0")]),
        );
    }
    assert!(!order::near_limit(&out.items, false));
    for i in 1..=500 {
        out.add(
            "/",
            ElementKind::NamedRange,
            Props::new()
                .with(Key::wire("name"), format!("Test_{i}"))
                .with(Key::wire("ref"), "1"),
        );
    }
    assert!(order::near_limit(&out.items, false));
}
