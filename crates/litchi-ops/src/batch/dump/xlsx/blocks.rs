//! Preserve the cells when individual formatted sets would retain a copy
//! of the worksheet for every change, or exhaust the command count.
use super::row_sheet;
use super::{BatchItem, Key, Out, Props, SemanticLimits};
#[cfg(test)]
use super::{history, trial};
use litchi_sheet::Cell;

fn cell(path: Option<&str>) -> Option<(&str, &str)> {
    let (sheet, at) = path?.rsplit_once('/')?;
    Cell::from_a1(at).ok()?;
    Some((sheet, at))
}

/// Keep the scalar commands whenever the complete list fits the item
/// limit. Check history once, after all other commands are in order.
pub(super) fn prepare(out: &mut Out, extra: usize) -> bool {
    if out.items.len() + extra <= SemanticLimits::default().max_operations() {
        return false;
    }
    pack(out);
    true
}

/// Only used when neither a complete nor a scalar replay fits.
pub(super) fn separate_styles(out: &mut Out, tags: &mut Vec<u32>, labels: &mut Vec<super::Label>) {
    let mut styles = Vec::new();
    let mut index = 0;
    // Keep values before formatting, even within a block. Give the
    // original style assignments their own places in the trial instead
    // of discarding all of them on the first publication failure.
    out.items.retain_mut(|item| {
        let tag = &mut tags[index];
        index += 1;
        if item.kind.as_deref() != Some("cells") {
            return true;
        }
        let props = item.props.as_mut().expect("block assignments");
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
        if props.is_empty() {
            *tag = u32::MAX;
        }
        !props.is_empty()
    });
    tags.retain(|t| *t != u32::MAX);
    for style in styles {
        labels.push(super::Label {
            sheet: style
                .path
                .as_deref()
                .and_then(super::sheet_number)
                .unwrap_or(0),
            what: super::FORMATTING,
            name: None,
        });
        tags.push(labels.len() as u32);
        out.items.push(style);
    }
}

/// Separate one address, including its type and formatting, for a
/// bounded retry. Never separate properties of the same cell.
pub(super) fn take_first(block: &mut BatchItem<'static>) -> Option<BatchItem<'static>> {
    let props = block.props.as_mut()?;
    let key = props.as_slice().first()?.0.as_str().split_once('.')?.0;
    let n = props
        .iter()
        .take_while(|(k, _)| k.as_str().split_once('.').is_some_and(|(at, _)| at == key))
        .count();
    if n == props.len() {
        return None;
    }
    let mut first = BatchItem::new("import");
    first.path = block.path.clone();
    first.kind = block.kind.clone();
    let mut fields = std::mem::take(props).into_iter();
    first.props = Some(fields.by_ref().take(n).collect());
    props.extend(fields);
    Some(first)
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
    pack_tagged(out, &mut Vec::new());
}

/// The complete plan can already have been ordered. Preserve the labels
/// of the non-cell commands when packing that plan for a retry.
pub(super) fn pack_tagged(out: &mut Out, tags: &mut Vec<u32>) {
    pack_cells(out, tags, false);
}

/// Preserve source and report cell commands while collecting expensive
/// formatted runs. Each import carries the complete original assignments.
pub(super) fn pack_styled(out: &mut Out) {
    pack_cells(out, &mut Vec::new(), true);
}
fn pack_cells(out: &mut Out, tags: &mut Vec<u32>, styled_only: bool) {
    let tracked = !tags.is_empty();
    let mut old = std::mem::take(tags).into_iter();
    let mut blocks: Vec<BatchItem<'static>> = Vec::new();
    let limits = SemanticLimits::default();
    let mut remaining = 0;
    let mut targets = 0;
    for item in std::mem::take(&mut out.items) {
        let tag = old.next().unwrap_or_default();
        let styled = !styled_only
            || item.props.as_ref().is_some_and(|p| {
                p.len() > 1
                    && p.get(Key::wire("value")).is_some()
                    && p.get(Key::wire("type")).is_none()
            });
        let Some((sheet, at)) = cell(item.path.as_deref()).filter(|_| styled) else {
            if item.path.as_deref().and_then(row_sheet).is_none() {
                out.items.append(&mut blocks);
            }
            if tracked {
                tags.resize(out.items.len(), 0);
                tags.push(tag);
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
    if tracked {
        tags.resize(out.items.len(), 0);
    }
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
    let mut tags = vec![0];
    separate_styles(&mut out, &mut tags, &mut Vec::new());
    assert_eq!(tags, [0, 1]);
    assert_eq!(count(&out.items[1]), 2);
    assert_eq!(out.items[1].props.as_ref().unwrap().len(), 2);
    let body = out.items[0].props.as_ref().unwrap();
    assert!(body.get(Key::wire("A1.type")).is_some());
    assert!(body.get(Key::wire("A1.value")).is_some());
    assert!(body.get(Key::wire("B1.formula")).is_some());
}

#[cfg(test)]
#[test]
fn packing_keeps_the_whole_formatted_scalar_assignment() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    out.set(
        "/sheet[1]/A1",
        Props::from_wire([("numberformat", "#,##0.00"), ("value", "1")]),
    );
    out.set("/sheet[1]/A10000", Props::from_wire([("formula", "40+2")]));
    pack(&mut out);
    assert_eq!(count(&out.items[0]), 2);
    let props = out.items[0].props.as_ref().unwrap();
    for key in ["A1.numberformat", "A1.value", "A10000.formula"] {
        assert!(props.get(Key::wire(key)).is_some());
    }
    let first = take_first(&mut out.items[0]).unwrap();
    assert_eq!(first.props.unwrap().len(), 2);
    assert!(
        out.items[0]
            .props
            .as_ref()
            .unwrap()
            .get(Key::wire("A10000.formula"))
            .is_some()
    );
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
    assert!(history::estimate(&out.items).atomic < SemanticLimits::default().max_snapshot_bytes());
    out.items.clear();
    for _ in 0..500 {
        out.add(
            "/sheet[1]",
            ElementKind::ConditionalFormatting,
            Props::from_wire([("type", "formula"), ("ref", "A1"), ("formula", "A1>0")]),
        );
    }
    assert!(history::estimate(&out.items).fits());
    for i in 1..=500 {
        out.add(
            "/",
            ElementKind::NamedRange,
            Props::new()
                .with(Key::wire("name"), format!("Test_{i}"))
                .with(Key::wire("ref"), "1"),
        );
    }
    assert!(!history::estimate(&out.items).fits());
}

#[cfg(test)]
#[test]
fn a_replayable_scalar_run_keeps_its_command_boundaries() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    for row in 1..=80 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new()
                .with(Key::wire("font.bold"), row % 2 == 0)
                .with(Key::wire("value"), "X".repeat(6_000)),
        );
    }
    assert!(history::estimate(&out.items).fits());
    assert!(!prepare(&mut out, 0));
    assert_eq!(out.items.len(), 80);
}

#[cfg(test)]
#[test]
fn a_plan_with_additions_only_needs_the_combined_trial() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    for row in 1..=80 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new()
                .with(Key::wire("font.bold"), true)
                .with(Key::wire("value"), "X".repeat(6_000)),
        );
    }
    assert!(history::estimate(&out.items).fits());
    trial::REPLAYS.set(0);
    assert!(!prepare(&mut out, 1));
    assert_eq!(trial::REPLAYS.get(), 0);
    out.set("/sheet[1]", Props::new().with(Key::wire("zoom"), 125));
    let mut tags = vec![0; out.items.len()];
    *tags.last_mut().unwrap() = 1;
    pack_tagged(&mut out, &mut tags);
    assert_eq!(tags, [0, 1]);
    assert_eq!(count(&out.items[0]), 80);
}
