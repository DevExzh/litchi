//! Discard classic array results that no longer describe their inputs.
//! Work from the normalized edit and the original stores. Derived clears
//! must not feed back into the decision for another array in this edit.

use super::{
    Action, Address, Cell, Payload, Rect, Result, SheetActions, Workbook, Worksheet, WorksheetKind,
};
use crate::cell::Value;
use crate::formula::{Cache, Kind};
use litchi_sheet::formula::{Expr, Function, SheetScope, Target, text};
use std::collections::BTreeMap;

mod presence;

type Edits = BTreeMap<usize, SheetActions>;

// Refresh writes derived caches without changing the formula or its inputs.
pub(super) fn writes(action: &Action) -> bool {
    matches!(action, Action::Remove)
        || action
            .payload()
            .is_some_and(|p| !matches!(p, Payload::Cache(_)))
}

pub(super) fn invalidate(book: &Workbook, edits: &mut Edits, names: bool) -> Result<bool> {
    if !names && !edits.values().any(|s| s.cells.values().any(writes)) {
        return Ok(false);
    }
    let stale = Inputs::new(book, edits).stale()?;
    let changed = !stale.sheets.is_empty();
    for (position, cells) in stale.sheets {
        let targets = &mut edits.entry(position).or_default().cells;
        for at in cells {
            let action = targets.entry(at).or_insert(Action::Update {
                payload: None,
                style: None,
            });
            // Never mask a conflicting author edit from group validation.
            if !writes(action) {
                action.set_payload(Payload::Cache(None));
            }
        }
    }
    Ok(changed)
}

#[derive(Default)]
struct Stale {
    sheets: Vec<(usize, Vec<Address>)>,
    removes_shared_strings: bool,
}

struct Inputs<'a> {
    book: &'a Workbook,
    edits: &'a Edits,
    moved: Option<(usize, &'a [Rect])>,
    remaining: usize,
}

impl<'a> Inputs<'a> {
    fn new(book: &'a Workbook, edits: &'a Edits) -> Self {
        Self {
            book,
            edits,
            moved: None,
            remaining: 1_048_576,
        }
    }

    fn stale(mut self) -> Result<Stale> {
        let mut result = Stale::default();
        for sheet in self.book.sheets() {
            if sheet.kind() != WorksheetKind::Worksheet
                || !*sheet.data.has_arrays.get_or_init(|| {
                    if let Some(store) = sheet.data.cells.get() {
                        return store.arrays.is_some();
                    }
                    if matches!(sheet.data.scalar_rows.get(), Some(Some(_))) {
                        return false;
                    }
                    self.book
                        .inner
                        .package
                        .get_part(sheet.part_uri())
                        .is_ok_and(|part| presence::has_array(part.blob()))
                })
            {
                continue;
            }
            let Ok(store) = sheet.store() else {
                // An unrelated unreadable worksheet is never an edit target.
                continue;
            };
            if store.arrays.is_none() {
                continue;
            }
            let mut cells = Vec::new();
            let pending = self.edits.get(&sheet.position());
            for entry in store.entries() {
                let Cell::Formula(formula) = &entry.cell else {
                    continue;
                };
                if !matches!(formula.kind(), Kind::Array { .. })
                    || entry.cell_metadata.is_some()
                    || entry.value_metadata.is_some()
                {
                    continue;
                }
                let area = formula
                    .kind()
                    .result_range()
                    .unwrap_or(Rect::single(entry.address));
                if area.start() != entry.address
                    || pending.is_some_and(|s| s.array_edit == Some(area))
                    || !self.affected(&sheet, formula.text(), 0)
                {
                    continue;
                }
                for cell in store.entries_in(area) {
                    if cell.cell_metadata.is_some() || cell.value_metadata.is_some() {
                        continue;
                    }
                    if matches!(cell.cell, Cell::Value(_))
                        || cell.address == entry.address && formula.cached().is_some()
                    {
                        // A formula does not record how its text result is stored.
                        result.removes_shared_strings |= cell.shared_string.is_some()
                            || matches!(
                                &cell.cell,
                                Cell::Formula(formula)
                                    if matches!(formula.cached().map(Cache::value), Some(Value::Text(_)))
                            );
                        cells.push(cell.address);
                    }
                }
            }
            if !cells.is_empty() {
                result.sheets.push((sheet.position(), cells));
            }
        }
        Ok(result)
    }

    // Only retain a cache if every dependency can be proven unchanged.
    // The shared visit budget also bounds repeated and cyclic references.
    fn affected(&mut self, sheet: &Worksheet, formula: &str, depth: usize) -> bool {
        if depth >= 32 || self.remaining == 0 {
            return true;
        }
        let Ok(expr) = text::parse(formula) else {
            return true;
        };
        let mut dirty = false;
        expr.walk(&mut |e| {
            if dirty {
                return;
            }
            dirty = match e {
                Expr::Reference(r) => {
                    let (first, last) = match r.target {
                        Target::Cell(a) => (a, a),
                        Target::Area(a, b) => (a, b),
                        _ => {
                            dirty = true;
                            return;
                        },
                    };
                    let input = match &r.scope {
                        SheetScope::Local => Some(sheet.clone()),
                        SheetScope::Sheet(name) => self.book.sheet(name.as_str()).ok().flatten(),
                        _ => None,
                    };
                    input.is_none_or(|s| {
                        let Ok(start) = Address::at(first.row, first.column) else {
                            return true;
                        };
                        let Ok(area) = Rect::new(start, last.row + 1, last.column + 1) else {
                            return true;
                        };
                        self.range(&s, area, depth).unwrap_or(true)
                    })
                },
                Expr::Name(_) | Expr::Structured(_) | Expr::Call(Function::Custom(_), _) => true,
                Expr::Call(Function::Named(name), _) => {
                    matches!(name.as_str(), "OFFSET" | "INDIRECT")
                },
                _ => false,
            }
        });
        dirty
    }

    fn range(&mut self, sheet: &Worksheet, area: Rect, depth: usize) -> Result<bool> {
        let pending = self.edits.get(&sheet.position());
        if self.moved.is_some_and(|(position, ranges)| {
            position == sheet.position() && ranges.iter().any(|&r| crate::merge::overlaps(r, area))
        }) {
            return Ok(true);
        }
        // An uncached producer can cover a reference without having a cell there.
        if pending
            .and_then(|s| s.array_edit)
            .is_some_and(|a| crate::merge::overlaps(a, area))
        {
            return Ok(true);
        }
        for row in area.start().row().get()..area.end().0 {
            for column in area.start().column().get()..area.end().1 {
                if self.remaining == 0 {
                    return Ok(true);
                }
                self.remaining -= 1;
                let at = Address::at(row, column)?;
                if pending.is_some_and(|s| s.cells.get(&at).is_some_and(writes)) {
                    return Ok(true);
                }
                let anchor = sheet.array_at(at)?.map_or(at, |r| r.start());
                if let Some(Cell::Formula(input)) =
                    sheet.store_for_cell(anchor)?.entry(anchor).map(|e| &e.cell)
                    && self.affected(sheet, input.text(), depth + 1)
                {
                    return Ok(true);
                }
            }
        }
        Ok(false)
    }
}

/// Structural writers splice worksheet records outside the cell editor.
/// They already guard the changed rectangle and request recalculation.
pub(crate) fn invalidate_region(
    book: &Workbook,
    staged: &mut crate::part_edit::Staged,
    position: usize,
    moved: &[Rect],
) -> Result<bool> {
    let edits = Edits::new();
    let mut inputs = Inputs::new(book, &edits);
    inputs.moved = Some((position, moved));
    let stale = inputs.stale()?;
    if stale.removes_shared_strings {
        staged.request_string_census();
    }
    let changed = !stale.sheets.is_empty();
    for (position, cells) in stale.sheets {
        let Some(sheet) = book.sheet(position)? else {
            continue;
        };
        let uri = sheet.part_uri();
        let changes: BTreeMap<_, _> = cells
            .into_iter()
            .map(|at| {
                (
                    at,
                    Action::Update {
                        payload: Some(Payload::Cache(None)),
                        style: None,
                    },
                )
            })
            .collect();
        let xml = crate::raw::worksheet::edit::rewrite(staged.blob(uri)?, sheet.name(), changes)?;
        staged.replace_blob(uri, xml)?;
    }
    Ok(changed)
}
