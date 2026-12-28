//! The scalar worksheet projection. Keep this plan independent of
//! additional content, including empty strings and hidden names.
use super::{
    BatchItem, CELLS, EXTENSION, Key, LINKED, Label, NAMES, Out, PREFIX, RULES, SemanticLimits,
    Sheets, TABLES, blocks, extent, fallback, order, place, sheet_number, trial,
};
use litchi_sheet::Cell;
use std::collections::HashSet;

pub(super) fn project(
    sheets: &mut Sheets,
    out: &mut Out,
    book: &crate::format::xlsx::Node<'_>,
    required: usize,
    rows: usize,
    labels: &[Label],
) {
    let (tags, _) = order::arrange(&mut out.items, required, rows, labels, &[], true);
    let near = order::core_near(&out.items);
    let skipped = &mut sheets.skipped;
    if near || out.items.len() > SemanticLimits::default().max_operations() {
        let used = book.dump_name_uses(true, &out.items, None);
        let (mut ranks, by_rank) = super::number(tags, labels, &used);
        out.xlsx_verified = trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            near,
            &|items, _| order::core_history(items),
            &mut |items, rank, item| {
                let label = &labels[by_rank[rank as usize - 1]];
                let list = item.props.as_ref().and_then(|p| p.get(Key::wire("merge")));
                if let Some(list) = list.and_then(crate::PropValue::as_text) {
                    // A populated anchor has a command that can take its
                    // merge, though a list for the sheet does not fit.
                    fallback(items, label.sheet, list, skipped);
                }
            },
        );
    }
}
type Item = BatchItem<'static>;
type Group = Vec<(usize, Item)>;

fn cell(item: &Item) -> Option<(usize, Cell)> {
    let path = item.path.as_deref()?;
    let sheet = sheet_number(path)?;
    Some((sheet, Cell::from_a1(path.rsplit_once('/')?.1).ok()?))
}

fn field<'a>(item: &'a Item, key: &'static str) -> Option<&'a str> {
    item.props.as_ref()?.get(Key::wire(key))?.as_text()
}

// Paths identify sets. Named ranges also have a scope, while several
// validations or comments can share a parent.
fn key(item: &Item) -> (&str, &str, &str, &str) {
    let kind = item.kind.as_deref().unwrap_or_default();
    let path = item
        .path
        .as_deref()
        .or(item.parent.as_deref())
        .unwrap_or_default();
    let first = item
        .props
        .as_ref()
        .and_then(|p| p.as_slice().first())
        .map_or("", |(k, _)| k.as_str());
    (
        path,
        kind,
        if kind == "namedrange" {
            field(item, "scope").unwrap_or_default()
        } else {
            first
        },
        field(item, "name")
            .or_else(|| field(item, "ref"))
            .unwrap_or_default(),
    )
}

/// Keep every mode in which the original scalar commands work. If all
/// tabs precede the cells, interleaving may recover the other mode too.
pub(super) fn verified(mut out: Out) -> Option<(Out, trial::Modes)> {
    if out.xlsx_verified {
        return Some((out, trial::Modes::Both));
    }
    let modes = trial::Modes::of(out.format, &out.items);
    if modes != Some(trial::Modes::Both)
        && interleave(&mut out.items, |items| trial::accepts(out.format, items))
    {
        return Some((out, trial::Modes::Both));
    }
    modes.map(|m| (out, m))
}

fn interleave(items: &mut [Item], accept: impl FnOnce(&[Item]) -> bool) -> bool {
    let Some(end) = items
        .iter()
        .rposition(|i| i.kind.as_deref() == Some("sheet"))
    else {
        return false;
    };
    let mut sheet = 1;
    let mut keys = Vec::with_capacity(items.len());
    let mut moved = false;
    for (i, item) in items.iter().enumerate() {
        let key = if item.kind.as_deref() == Some("sheet") {
            sheet += 1;
            sheet
        } else if let Some((owner, _)) = cell(item)
            && field(item, "formula").is_none()
        {
            moved |= owner < sheet;
            owner
        } else if i < end {
            sheet
        } else {
            usize::MAX
        };
        keys.push(key);
    }
    if moved {
        let mut order: Vec<_> = (0..items.len()).collect();
        order.sort_by_key(|&i| keys[i]);
        let mut original: Vec<_> = (0..items.len() as u32).collect();
        order::permute(items, &mut original, order);
        if !accept(items) {
            let mut undo = vec![0; items.len()];
            for (i, &at) in original.iter().enumerate() {
                undo[at as usize] = i;
            }
            order::permute(items, &mut original, undo);
            return false;
        }
    }
    moved
}

/// Grow a successful projection in independent steps. A rejected group
/// leaves every previously verified command in place.
pub(super) fn extend(
    sheets: &mut Sheets,
    out: &mut Out,
    base: (Out, trial::Modes),
    labels: &[Label],
    tags: &[u32],
    used: &[bool],
    tables: &HashSet<String>,
) {
    let (mut core, modes) = base;
    let mut additions = Additions {
        sheets,
        labels,
        modes,
    };
    let mut dependencies = Vec::new();
    let mut settings = Vec::new();
    let mut names = Vec::new();
    let mut rules = Vec::new();
    let mut cells = Vec::new();
    let mut empty = Vec::new();
    let kept: HashSet<_> = core.items.iter().filter_map(cell).collect();
    let other: HashSet<_> = core
        .items
        .iter()
        .filter(|i| cell(i).is_none())
        .map(key)
        .collect();
    let tabs = 1 + core
        .items
        .iter()
        .filter(|i| i.kind.as_deref() == Some("sheet"))
        .count();
    let mut packed = false;
    let mut added_tabs = 0;
    for (mut item, &tag) in std::mem::take(&mut out.items).into_iter().zip(tags) {
        let label = tag.checked_sub(1).map(|i| &labels[i as usize]);
        let what = label.map(|l| l.what);
        if item.kind.as_deref() == Some("sheet") {
            added_tabs += 1;
            if added_tabs >= tabs {
                settings.push((0, item));
            }
            continue;
        }
        let group = if matches!(what, Some(RULES | EXTENSION | LINKED | PREFIX)) {
            &mut rules
        } else if item.kind.as_deref() == Some("cells") {
            packed = true;
            let sheet = sheet_number(item.path.as_deref().unwrap()).unwrap();
            let props = item.props.as_mut().unwrap();
            // A stored empty text is absent from the scalar projection.
            // Keep these cells in their own step, even inside a block.
            let mut blanks = crate::Props::new();
            let mut fields = crate::Props::new();
            let mut blank = false;
            let mut previous = None;
            let mut include = false;
            for (k, v) in std::mem::take(props) {
                let at = k
                    .as_str()
                    .split_once('.')
                    .and_then(|(at, _)| Cell::from_a1(at).ok());
                if previous != at {
                    previous = at;
                    include = at.is_none_or(|at| !kept.contains(&(sheet, at)));
                    blank = k.as_str().ends_with(".value") && v.as_text() == Some("");
                }
                if include {
                    if blank {
                        blanks.push(k, v);
                    } else {
                        fields.push(k, v);
                    }
                }
            }
            if !blanks.is_empty() {
                let mut block = BatchItem::new("import");
                block.kind = Some("cells".into());
                block.path = item.path.clone();
                block.props = Some(blanks);
                empty.push((0, block));
            }
            *props = fields;
            if props.is_empty() {
                continue;
            }
            &mut cells
        } else if let Some(at) = cell(&item) {
            if kept.contains(&at) {
                continue;
            }
            &mut cells
        } else if other.contains(&key(&item)) {
            continue;
        } else if let Some(label) = label {
            let referenced_table = label.what == TABLES
                && field(&item, "name").is_some_and(|n| tables.contains(&n.to_uppercase()));
            if label.name.is_some_and(|n| used[n]) || referenced_table {
                &mut dependencies
            } else if label.what == NAMES {
                &mut names
            } else {
                &mut settings
            }
        } else {
            continue;
        };
        group.push((tag as usize, item));
    }
    // Keep all fields of the scalar prefix together. Packing can reclaim
    // slots for additional values, but only if that encoding replays.
    let crowded = core.items.len()
        + names.len()
        + dependencies.len()
        + rules.len()
        + settings.len()
        + cells.len()
        + empty.len()
        > SemanticLimits::default().max_operations();
    if !kept.is_empty()
        && (modes != trial::Modes::Both
            || packed && (crowded || !cells.is_empty() || !empty.is_empty()))
    {
        let original = core.items.clone();
        if crowded {
            crate::format::xlsx::write::dump::remove_default_rename(&mut core.items, 1);
        }
        blocks::pack(&mut core);
        if trial::accepts(core.format, &core.items) {
            additions.modes = trial::Modes::Both;
        } else {
            core.items = original;
        }
    }
    let repaired = additions.try_group(&mut core, dependencies, true);
    additions.try_group(&mut core, settings, false);
    // The reader orders declarations by dependency. A later group can
    // reference the first, so never install it after a rejected prefix.
    if repaired {
        let split = names.len().div_ceil(2);
        additions.in_order(&mut core, names, split, true);
    } else {
        additions.omit(names);
    }
    additions.rules(&mut core, rules);
    additions.try_group(&mut core, empty, false);
    // One remaining import may span the entire rest of the worksheet.
    // Try its first complete cell separately, so a required sheet rename
    // does not cost a value even after the prefix has been packed.
    if let [(_, block)] = cells.as_mut_slice()
        && block.kind.as_deref() == Some("cells")
        && let Some(first) = blocks::take_first(block)
    {
        cells.insert(0, (0, first));
    }
    additions.in_order(&mut core, cells, 1, false);
    out.items = core.items;
}

struct Additions<'a> {
    sheets: &'a mut Sheets,
    labels: &'a [Label],
    modes: trial::Modes,
}

impl Additions<'_> {
    fn omit(&mut self, group: Group) {
        for (tag, item) in group {
            let label = tag.checked_sub(1).map(|i| &self.labels[i]);
            let sheet = label
                .map(|l| l.sheet)
                .or_else(|| item.path.as_deref().and_then(sheet_number))
                .unwrap_or(0);
            let what = match label.map(|l| l.what) {
                Some(LINKED | EXTENSION | PREFIX) => RULES,
                Some(kind) => kind,
                None if item.kind.as_deref() == Some("sheet") => "sheets",
                None => CELLS,
            };
            if let Some(label) = label {
                self.sheets.unnamed.extend(label.name);
            }
            let n = if item.kind.as_deref() == Some("cells") {
                blocks::count(&item)
            } else {
                extent(&item)
            };
            // These commands preceded any tail already omitted while
            // collecting the sheet, so their addresses come first.
            self.sheets
                .skipped
                .count_ranked(tag as u32, sheet, what, n, &|| place(&item));
        }
    }

    fn in_order(&mut self, core: &mut Out, mut group: Group, split: usize, names: bool) {
        let tail = group.split_off(split.min(group.len()));
        if self.try_group(core, group, names) {
            self.try_group(core, tail, names);
        } else {
            self.omit(tail);
        }
    }

    fn try_group(&mut self, core: &mut Out, group: Group, names: bool) -> bool {
        if group.is_empty() {
            return true;
        }
        if core.items.len() + group.len() > SemanticLimits::default().max_operations() {
            self.omit(group);
            return false;
        }
        let at = if names {
            // Put global definitions before their first possible use.
            // Scoped definitions also need their owning sheet.
            let sheet = group
                .iter()
                .map(|(tag, _)| self.labels[*tag - 1].sheet)
                .max()
                .unwrap_or(0);
            let mut tab = 1;
            let mut position = 1;
            for (i, item) in core.items.iter().enumerate() {
                if item.kind.as_deref() == Some("sheet") {
                    tab += 1;
                }
                if (tab <= sheet && item.kind.as_deref() == Some("sheet"))
                    || item.kind.as_deref() == Some("namedrange")
                    || (item.path.as_deref() == Some("/sheet[1]") && field(item, "name").is_some())
                {
                    position = i + 1;
                }
            }
            position
        } else {
            core.items
                .iter()
                .position(|i| {
                    i.props.as_ref().is_some_and(|p| {
                        p.get(Key::wire("protect")).is_some()
                            || p.get(Key::wire("workbook.lockStructure")).is_some()
                    })
                })
                .unwrap_or(core.items.len())
        };
        let (tags, items): (Vec<_>, Vec<_>) = group.into_iter().unzip();
        core.items.splice(at..at, items);
        if self.modes.accepts(core.format, &core.items) {
            return true;
        }
        let rejected = core.items.drain(at..at + tags.len());
        self.omit(tags.into_iter().zip(rejected).collect());
        false
    }

    // An indexed extension and every preceding rule form one replacement
    // for the standalone bars. Roll back the entire run on refusal.
    fn rules(&mut self, core: &mut Out, mut group: Group) {
        if group.is_empty() {
            return;
        }
        let mut original = std::mem::take(&mut core.items);
        let is_bar = |i: &Item| i.kind.as_deref() == Some("conditionalFormatting");
        core.items.extend(
            original
                .iter_mut()
                .filter(|i| !is_bar(i))
                .map(std::mem::take),
        );
        let mut room = SemanticLimits::default()
            .max_operations()
            .saturating_sub(core.items.len());
        let prefix = group
            .iter()
            .filter(|(t, _)| self.labels[*t - 1].what != RULES)
            .count();
        let mut skipped = Vec::new();
        room = room.saturating_sub(prefix);
        group.retain_mut(|(tag, item)| {
            if self.labels[*tag - 1].what != RULES {
                return true;
            }
            if room > 0 {
                room -= 1;
                return true;
            }
            skipped.push((*tag, std::mem::take(item)));
            false
        });
        self.omit(skipped);
        if !self.try_group(core, group, false) {
            for (slot, item) in original
                .iter_mut()
                .filter(|i| !is_bar(i))
                .zip(core.items.drain(..))
            {
                *slot = item;
            }
            core.items = original;
        }
    }
}

#[cfg(test)]
#[test]
fn a_scalar_retry_keeps_the_name_and_validation_around_a_forward_formula() {
    use super::super::ElementKind;
    use crate::Props;
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    out.add(
        "/",
        ElementKind::Sheet,
        Props::from_wire([("name", "Later")]),
    );
    out.add(
        "/",
        ElementKind::NamedRange,
        Props::from_wire([("name", "Target"), ("scope", "Later"), ("ref", "Later!A1")]),
    );
    out.set(
        "/sheet[1]/A1",
        Props::from_wire([("formula", "Later!Target")]),
    );
    out.set("/sheet[1]/B1", Props::from_wire([("value", "1")]));
    out.add(
        "/sheet[1]",
        ElementKind::DataValidation,
        Props::from_wire([
            ("ref", "A1"),
            ("type", "whole"),
            ("operator", "greaterThan"),
            ("formula1", "0"),
        ]),
    );
    let original = out.items.clone();
    assert!(!interleave(&mut out.items, |_| false));
    assert_eq!(out.items, original);
    assert!(interleave(&mut out.items, |_| true));
    assert_eq!(out.items[0].path.as_deref(), Some("/sheet[1]/B1"));
    assert_eq!(out.items[2].kind.as_deref(), Some("namedrange"));
    assert_eq!(out.items[4].kind.as_deref(), Some("dataValidation"));
    assert!(trial::accepts(out.format, &out.items));
}
