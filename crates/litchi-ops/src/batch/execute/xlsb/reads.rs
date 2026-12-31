//! An XLSB cell edit rebuilds the worksheet. For independent scalar cells,
//! read each cell from one publication instead of rebuilding it per value.

use super::{Indexed, Input, candidate};
use crate::BatchItem;
use crate::batch::Command;
use crate::batch::execute::{Applied, Edit, ItemResult, fields, pending, read, set_fields};
use crate::transaction::SemanticLimits;
use litchi_sheet::Cell;
use std::collections::HashSet;

fn scalar<'a>(item: &'a BatchItem<'_>) -> Option<(&'a str, Cell, usize)> {
    // A formula can read cells changed by a later command.
    if item
        .props
        .as_ref()?
        .get(crate::Key::wire("formula"))
        .is_some()
    {
        return None;
    }
    let (sheet, bytes, address, _) = candidate(item, false)?;
    // The get repeats the same path, with no other variable-length field.
    Some((sheet, address?, bytes.saturating_mul(2)))
}

fn paired(set: &BatchItem<'_>, get: &BatchItem<'_>) -> bool {
    get.command == Command::Get && get.path == set.path && fields(get, &["path", "depth"]).is_ok()
}

/// Only look ahead following a read. The ordinary group dispatcher owns
/// anything left in the retry buffer, including an unmatched final set.
pub(super) fn collect<'i>(
    first: &Indexed<'i>,
    source: &mut Input<'_, 'i>,
    limits: SemanticLimits,
) -> Option<Vec<Indexed<'i>>> {
    let (sheet, cell, charge) = scalar(&first.1)?;
    let mut budget = limits.max_staged_bytes().checked_sub(charge)?;
    let get = source.next_if(|(i, get)| *i < limits.max_operations() && paired(&first.1, get))?;
    let mut tail = vec![get];
    let mut seen = HashSet::from([cell]);
    const MAX_PAIRS: usize = 128;
    while tail.len() + 1 < 2 * MAX_PAIRS {
        let Some(set) = source.next_if(|(i, item)| {
            *i < limits.max_operations()
                && scalar(item).is_some_and(|(parent, at, cost)| {
                    if parent != sheet || cost > budget || !seen.insert(at) {
                        return false;
                    }
                    budget -= cost;
                    true
                })
        }) else {
            break;
        };
        let get = source.next_if(|(i, get)| *i < limits.max_operations() && paired(&set.1, get));
        tail.push(set);
        let Some(get) = get else { break };
        tail.push(get);
    }
    Some(tail)
}

/// Each get names exactly the preceding cell. Later writes touch different
/// coordinates and leave its value, style, links and merge state alone.
/// A refusal at either stage retries in wire order with the original budget.
pub(super) fn publish(
    edit: &mut Edit,
    pairs: &[Indexed<'_>],
    results: &mut Vec<ItemResult>,
    remaining: &mut usize,
) -> bool {
    let start = results.len();
    let mut bytes = *remaining;
    let attempt = edit.isolated(|edit| {
        let mut changes = Vec::with_capacity(pairs.len() / 2);
        for (index, set) in pairs.iter().step_by(2) {
            let (path, props) = set_fields(set)?;
            changes.push(
                edit.coalesce_set(path, props, *index)?
                    .ok_or_else(|| pending("not a scalar cell"))?,
            );
        }
        if !edit.independent_xlsb_values(changes.len()) {
            return Err(pending("cell reads need separate revisions"));
        }
        let file = edit.read_candidate()?;
        for ((index, get), changed) in pairs.iter().skip(1).step_by(2).zip(changes) {
            let output = read::run(file, Command::Get, get, *index, &mut bytes)?;
            results.push(ItemResult::Applied(Applied {
                path: None,
                changed,
                warnings: Box::default(),
                found: 0,
            }));
            results.push(ItemResult::Read(output));
        }
        Ok(())
    });
    if attempt.is_err() {
        results.truncate(start);
        return false;
    }
    *remaining = bytes;
    true
}
