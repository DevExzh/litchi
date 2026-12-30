//! Saved results belong only to intermediate batch snapshots. Remember them
//! at the point of invalidation, before the worksheet writer moves the cells.
use super::{Address, Cell, Edits, Event, Rect, Result, Stale, Value, Workbook, input};
use litchi_opc::PackURI;
use std::{collections::BTreeSet, sync::Arc};

type Saved = Vec<(Address, Value)>;

#[derive(Default, Clone)]
pub(crate) struct BatchKeys(Option<Arc<Vec<(PackURI, Saved)>>>);

impl std::fmt::Debug for BatchKeys {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str("BatchKeys")
    }
}

impl BatchKeys {
    pub(crate) fn enabled(&self) -> bool {
        self.0.is_some()
    }

    pub(crate) fn enable(&mut self, active: bool) {
        if active {
            self.0.get_or_insert_with(Default::default);
        } else {
            self.0 = None;
        }
    }

    pub(crate) fn get(&self, uri: &PackURI, at: Address) -> Option<&Value> {
        let (_, keys) = self.0.as_ref()?.iter().find(|(part, _)| part == uri)?;
        let pos = keys.binary_search_by_key(&at, |(addr, _)| *addr).ok()?;
        Some(&keys[pos].1)
    }

    pub(super) fn update(
        &mut self,
        book: &Workbook,
        stale: &Stale,
        edits: &Edits,
        event: Event<'_>,
        removed: Option<&BTreeSet<usize>>,
    ) -> Result<()> {
        let Some(all) = self.0.as_mut() else {
            return Ok(());
        };
        if all.is_empty() && stale.sheets.is_empty() {
            return Ok(());
        }
        for sheet in book.sheets() {
            let tab = sheet.position();
            let uri = sheet.part_uri();
            let existing = all.iter().position(|(p, _)| p == uri);
            if removed.is_some_and(|s| s.contains(&tab)) {
                if let Some(i) = existing {
                    Arc::make_mut(all).swap_remove(i);
                }
                continue;
            }
            let stale = stale.sheets.get(&tab);
            let actions = edits.get(&tab);
            let moved = matches!(event,Event::Sort(s,..)|Event::Region(s,..)|Event::Shift{sheet:s,..} if s==tab);
            if stale.is_none() && (existing.is_none() || !moved && actions.is_none()) {
                continue;
            }
            let all = Arc::make_mut(all);
            let i = existing.unwrap_or_else(|| {
                all.push((uri.clone(), Vec::new()));
                all.len() - 1
            });
            let keys = &mut all[i].1;
            // An explicit write ends the old formula's lifetime even if a
            // later command happens to put the very same expression back.
            if let Some(changes) = actions {
                keys.retain(|(at, _)| {
                    !changes.cells.get(at).is_some_and(input)
                        && !changes.array_edit.is_some_and(|r| r.contains(*at))
                });
            }
            if let Some(cells) = stale {
                let store = sheet.store()?;
                for &at in cells {
                    if let Some(entry) = store.entry(at)
                        && let Cell::Formula(formula) = &entry.cell
                        && let Some(cache) = formula.cached()
                    {
                        keys.push((at, cache.value().clone()));
                    }
                }
            }
            if moved {
                keys.retain_mut(|(at, _)| {
                    let Some(next) = destination(*at, event) else {
                        return false;
                    };
                    *at = next;
                    true
                });
            }
            if moved || stale.is_some() {
                keys.sort_unstable_by_key(|v| v.0);
            }
        }
        Ok(())
    }
}

fn destination(at: Address, event: Event<'_>) -> Option<Address> {
    let row = at.row().get();
    let col = at.column().get();
    match event {
        Event::Sort(_, area, to) if area.contains(at) => Address::at(to(row), col).ok(),
        Event::Shift {
            translation, rows, ..
        } => {
            let d = i32::try_from(translation(Rect::single(at))?).ok()?;
            if rows {
                Address::at(row.checked_add_signed(d)?, col).ok()
            } else {
                Address::at(row, col.checked_add_signed(d)?).ok()
            }
        },
        Event::Region(_, areas) if areas.iter().any(|r| r.contains(at)) => None,
        _ => Some(at),
    }
}
