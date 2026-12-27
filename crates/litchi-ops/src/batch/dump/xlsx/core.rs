//! The scalar worksheet projection. Keep this plan independent of
//! additional content, including empty strings and hidden names.
use super::{
    BatchItem, Key, Label, NAMES, Out, SemanticLimits, Sheets, extent, fallback, order, place,
    trial,
};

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
    let unnamed = &mut sheets.unnamed;
    if near || out.items.len() > SemanticLimits::default().max_operations() {
        let used = book.dump_name_uses(true, &out.items, None);
        let (mut ranks, by_rank) = super::number(tags, labels, &used);
        trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            near,
            &order::core_history,
            &mut |items, rank, item| {
                let label = &labels[by_rank[rank as usize - 1]];
                unnamed.extend(label.name);
                let list = item.props.as_ref().and_then(|p| p.get(Key::wire("merge")));
                if let Some(list) = list.and_then(crate::PropValue::as_text) {
                    // A populated anchor has a command that can take its
                    // merge, though a list for the sheet does not fit.
                    fallback(items, label.sheet, list, skipped);
                } else {
                    let (count, first) = (extent(&item), &|| place(&item));
                    skipped.count_ranked(rank, label.sheet, label.what, count, first);
                }
            },
        );
    }
}
use super::{
    AREA, CELLS, EXTENSION, FORMATTING, LINKED, PREFIX, RULES, TABLES, TITLES, blocks, sheet_number,
};
use litchi_sheet::Cell;
use std::collections::HashSet;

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
        field(item, "scope").unwrap_or(first),
        field(item, "name")
            .or_else(|| field(item, "ref"))
            .unwrap_or_default(),
    )
}

/// Grow a successful projection in independent steps. A rejected group
/// leaves every previously verified command in place.
pub(super) fn extend(
    sheets: &mut Sheets,
    out: &mut Out,
    mut core: Out,
    labels: &[Label],
    tags: &[u32],
    used: &[bool],
) {
    let mut additions = Additions { sheets, labels };
    let mut dependencies = Vec::new();
    let mut settings = Vec::new();
    let mut names = Vec::new();
    let mut rules = Vec::new();
    let mut cells = Vec::new();
    let mut styles = Vec::new();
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
            props.retain(&mut |key, _| {
                let at = key
                    .split_once('.')
                    .and_then(|(at, _)| Cell::from_a1(at).ok());
                at.is_none_or(|at| !kept.contains(&(sheet, at)))
            });
            if props.is_empty() {
                continue;
            }
            if what == Some(FORMATTING) {
                &mut styles
            } else {
                &mut cells
            }
        } else if let Some(at) = cell(&item) {
            if kept.contains(&at) {
                continue;
            }
            &mut cells
        } else if other.contains(&key(&item)) {
            continue;
        } else if let Some(label) = label {
            if label.name.is_some_and(|n| used[n]) || matches!(label.what, TABLES | AREA | TITLES) {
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
    if packed && !kept.is_empty() {
        let original = core.items.clone();
        blocks::pack(&mut core);
        if !trial::accepts(core.format, &core.items) {
            core.items = original;
        }
    }
    additions.try_group(&mut core, dependencies, true);
    additions.try_group(&mut core, settings, false);
    // The name reader returns dependencies before their aliases. A
    // bounded first step keeps that closure even for a large catalog.
    if names.len() > 1 {
        let rest = names.split_off(names.len().div_ceil(2));
        if additions.try_group(&mut core, names, true) {
            names = rest;
        } else {
            additions.omit(rest);
            names = Vec::new();
        }
    }
    additions.try_group(&mut core, names, true);
    additions.rules(&mut core, rules);
    if !cells.is_empty() {
        let rest = cells.split_off(1);
        if !additions.try_group(&mut core, cells, false) {
            additions.omit(rest);
            additions.omit(styles);
            out.items = core.items;
            return;
        }
        if !additions.try_group(&mut core, rest, false) {
            additions.omit(styles);
            out.items = core.items;
            return;
        }
    }
    additions.try_group(&mut core, styles, false);
    out.items = core.items;
}

struct Additions<'a> {
    sheets: &'a mut Sheets,
    labels: &'a [Label],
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
            self.sheets.skipped.count(sheet, what, n, &|| place(&item));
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
            core.items
                .iter()
                .rposition(|i| {
                    matches!(i.kind.as_deref(), Some("sheet" | "namedrange"))
                        || i.path.as_deref() == Some("/sheet[1]") && field(i, "name").is_some()
                })
                .map_or(1, |i| i + 1)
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
        if trial::accepts(core.format, &core.items) {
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
        let mut saved = Vec::new();
        let mut at = 0;
        core.items.retain_mut(|i| {
            if i.kind.as_deref() == Some("conditionalFormatting") {
                saved.push((at, std::mem::take(i)));
                false
            } else {
                at += 1;
                true
            }
        });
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
            for (at, item) in saved.into_iter().rev() {
                core.items.insert(at, item);
            }
        }
    }
}
