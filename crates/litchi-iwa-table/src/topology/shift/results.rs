//! The saved formula results that a reorder can change.
//!
//! References follow their cells, so most results stay correct. A result can
//! change when a range is read in another order, when a formula reads
//! positions, or when it reads such a result, in any table.

use std::collections::BTreeSet;

use super::{
    COLON_NODE, CellPatch, Fault, Out, Owner, Plan, TableSource, cfuuid_key, formula_containers,
    formula_entries, formula_hosts, formula_key, node_coordinate, optional_varint, reserve,
    resolve_relative, single_bytes, single_reference, single_varint, table_store, tract_intervals,
    w, whole_axis,
};
use crate::topology::storage::Reorder;

type Uid = (u64, u64);
type Interval = (u32, u32);
/// The table, row and column of every cell whose result can change.
type Changed = BTreeSet<(Uid, u32, u32)>;

const FUNCTION_NODE: u64 = 16;
const UNKNOWN_FUNCTION_NODE: u64 = 31;
/// `COLUMN`, `INDIRECT`, `OFFSET`, `ROW`, `REFERENCE.NAME`, `FORMULATEXT`.
const POSITION_FUNCTIONS: [u64; 6] = [22, 64, 101, 129, 322, 323];
/// References by identity, to categories or to linked cells.
const OPAQUE_REFERENCES: [u32; 4] = [15, 30, 38, 39];
const WHOLE: Interval = (0, u32::MAX);
/// Later passes only follow chains against the reading order.
const PASSES: usize = 16;

struct Read {
    table: Uid,
    rows: Interval,
    columns: Interval,
}

struct Formula {
    table: Uid,
    info: u64,
    row: u32,
    column: u32,
    reads: Vec<Read>,
    changed: bool,
}

const fn hull(first: Interval, second: Interval) -> Interval {
    let low = if first.0 < second.0 {
        first.0
    } else {
        second.0
    };
    let high = if first.1 > second.1 {
        first.1
    } else {
        second.1
    };
    (low, high)
}

impl Formula {
    fn tract(&self, tract: &[u8], rows: bool) -> Out<Interval> {
        if whole_axis(tract, rows)? {
            return Ok(WHOLE);
        }
        let host = if rows { self.row } else { self.column };
        Ok(tract_intervals(tract, rows, host)?
            .into_iter()
            .reduce(hull)
            .unwrap_or(WHOLE))
    }

    fn axis(&self, node: &[u8], rows: bool) -> Out<Interval> {
        let (field, host) = if rows {
            (27, self.row)
        } else {
            (26, self.column)
        };
        let Some((value, absolute)) = node_coordinate(node, field)? else {
            return Ok(WHOLE);
        };
        let index = resolve_relative(if absolute { 0 } else { host }, value)?;
        Ok((index, index))
    }

    fn scan(&mut self, array: &[u8]) -> Out<()> {
        for node in w::repeated_length_delimited_payloads(array, 1)? {
            let kind = optional_varint(node, 1)?;
            if kind == Some(COLON_NODE) {
                // The two endpoints became separate reads.
                if let Some(end) = self.reads.pop()
                    && let Some(begin) = self.reads.last_mut()
                {
                    begin.rows = hull(begin.rows, end.rows);
                    begin.columns = hull(begin.columns, end.columns);
                    continue;
                }
                self.changed = true;
            }
            self.changed |= kind == Some(UNKNOWN_FUNCTION_NODE)
                || (kind == Some(FUNCTION_NODE)
                    && optional_varint(node, 2)?
                        .is_some_and(|id| POSITION_FUNCTIONS.contains(&id)));
            for field in OPAQUE_REFERENCES {
                self.changed |= single_bytes(node, field)?.is_some();
            }
            let (rows, columns) = if let Some(tract) = single_bytes(node, 40)? {
                (self.tract(tract, true)?, self.tract(tract, false)?)
            } else if single_bytes(node, 26)?.is_some() || single_bytes(node, 27)?.is_some() {
                (self.axis(node, true)?, self.axis(node, false)?)
            } else {
                if let Some(thunk) = single_bytes(node, 14)? {
                    self.scan(thunk)?;
                }
                continue;
            };
            let table = match single_bytes(node, 28)? {
                Some(extra) => {
                    let uid = single_bytes(extra, 1)?.ok_or(Fault::Invalid)?;
                    cfuuid_key(uid)?.ok_or(Fault::Invalid)?
                },
                None => self.table,
            };
            reserve(&mut self.reads, 1)?;
            self.reads.push(Read {
                table,
                rows,
                columns,
            });
        }
        Ok(())
    }

    fn reads_any(&self, changed: &Changed) -> bool {
        self.reads.iter().any(|read| {
            let (table, (top, bottom), (left, right)) = (read.table, read.rows, read.columns);
            changed
                .range((table, top, left)..=(table, bottom, right))
                .any(|(_, _, column)| (left..=right).contains(column))
        })
    }

    const fn cell(&self) -> (Uid, u32, u32) {
        (self.table, self.row, self.column)
    }
}

/// Clear the results of `owners`' formulas that `order` can change.
pub(super) fn clear(
    package: &dyn TableSource,
    owners: &[Owner<'_>],
    edited: Uid,
    rows: bool,
    order: Reorder,
    output: &mut Plan,
) -> Out<()> {
    let mut formulas = Vec::new();
    for owner in owners {
        let Some(info) = single_reference(owner.data, 11)? else {
            continue;
        };
        let hosts = formula_hosts(package, owner.data)?;
        if hosts.is_empty() {
            continue;
        }
        let uid = single_bytes(owner.data, 1)?.ok_or(Fault::Invalid)?;
        let table = (
            single_varint(uid, 1)?.ok_or(Fault::Invalid)?,
            single_varint(uid, 2)?.ok_or(Fault::Invalid)?,
        );
        // An owner without a readable table has no saved results to clear.
        let Ok(store) = table_store(package, info) else {
            continue;
        };
        let containers = formula_containers(package, store)?;
        let entries = formula_entries(&containers)?;
        for (row, column) in hosts {
            let Ok(key) = formula_key(package, store, row, column) else {
                continue;
            };
            let entry = entries.get(&key).ok_or(Fault::Invalid)?;
            let mut formula = Formula {
                table,
                info,
                row,
                column,
                reads: Vec::new(),
                changed: false,
            };
            let array = single_bytes(entry.formula, 1)?.ok_or(Fault::Invalid)?;
            formula.changed |= formula.scan(array).is_err();
            formula.changed |= formula.reads.iter().any(|read| {
                let (low, high) = if rows { read.rows } else { read.columns };
                let held = |index| (low..=high).contains(&index);
                read.table == edited
                    && low < high
                    && (held(order.from) || (order.swap && held(order.to)))
            });
            reserve(&mut formulas, 1)?;
            formulas.push(formula);
        }
    }
    let mut changed: Changed = formulas
        .iter()
        .filter(|formula| formula.changed)
        .map(Formula::cell)
        .collect();
    for pass in 0..=PASSES {
        if changed.is_empty() {
            return Ok(());
        }
        let mut grew = false;
        let mut follow = |formula: &mut Formula| {
            if !formula.changed && (pass == PASSES || formula.reads_any(&changed)) {
                formula.changed = true;
                grew = true;
                changed.insert(formula.cell());
            }
        };
        if pass % 2 == 0 {
            formulas.iter_mut().for_each(&mut follow);
        } else {
            formulas.iter_mut().rev().for_each(&mut follow);
        }
        if !grew {
            break;
        }
    }
    for formula in formulas.iter().filter(|formula| formula.changed) {
        output.cell(CellPatch {
            info: formula.info,
            row: formula.row,
            column: formula.column,
            clear_cache: true,
            error: false,
            formula_key: None,
        })?;
    }
    Ok(())
}
