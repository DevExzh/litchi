//! Existing literal conditionals that can be refreshed from a scalar edit.
//!
//! The graph planner still checks each dependency and rejects a supplied
//! result that would feed another calculation. Only the literal is taken
//! from the AST. Formula entries and their reference counts stay unchanged.

use litchi_iwa_protos::numbers_formula_codec::{
    BranchLiteral, DecodeOptions, FormulaContext, inspect_literal_if, may_end_in_literal_if,
};

use super::{
    Change, Error, ExistingFormulaCache, FormulaCachedValue, Input, Package, Path,
    PreparedTileCache, Table, Value, allocation, as_u64, authorized_cache_phase,
    binary_search_work, budget, cache, cache_refusal, exact_capacity, formula_author, resolve,
    tile,
};
use crate::table::At;

#[derive(Debug)]
pub(in crate::package::table_cell_edit) struct TextRefresh<'a> {
    coordinate: cache::Coordinate,
    formula: u32,
    pub(in crate::package::table_cell_edit) old_key: u32,
    pub(in crate::package::table_cell_edit) text: &'a str,
}

#[derive(Default)]
pub(super) struct Conditionals<'a> {
    pub(super) refreshes: Vec<TextRefresh<'a>>,
    pub(super) supplied: Vec<cache::AuthoredFormulaCache<'a>>,
}

fn reserved<T>(
    count: usize,
    budget: &mut budget::TransactionBudget,
    path: Path,
) -> Result<Vec<T>, Error> {
    super::super::reserve_retained_vec::<T>(budget, count, path)?;
    let mut values = Vec::new();
    values
        .try_reserve_exact(count)
        .map_err(|_| allocation(count))?;
    exact_capacity(&values, count, path)?;
    Ok(values)
}

pub(super) fn prepare<'a>(
    source: &Package,
    target: &resolve::Target,
    table: &Table,
    changes: &[Change],
    payloads: &[cache::FormulaPayload<'a>],
    caches: &[ExistingFormulaCache],
    budget: &mut budget::TransactionBudget,
    path: Path,
) -> Result<Conditionals<'a>, Error> {
    if payloads.len() != caches.len() {
        return Err(Error::InvalidSource { path });
    }
    if caches.is_empty() {
        return Ok(Conditionals::default());
    }
    budget.reserve(budget::Usage {
        transaction_work: as_u64(changes.len()),
        ..budget::Usage::default()
    })?;
    if !changes.iter().any(|change| {
        matches!(
            change.input_ref(),
            None | Some(Input::Boolean(_) | Input::Number(_))
        )
    }) {
        return Ok(Conditionals::default());
    }
    budget.reserve(budget::Usage {
        transaction_work: as_u64(caches.len())
            .checked_mul(2)
            .ok_or(Error::InvalidSource { path })?,
        ..budget::Usage::default()
    })?;
    // Only an exact terminal IF node can qualify. Exclude all other
    // expressions before decoding or reserving any additional vectors.
    let candidates = payloads.iter().zip(caches).filter(|(payload, saved)| {
        saved.formula_error.is_none()
            && matches!(
                saved.value,
                Some(
                    tile::FormulaCacheValue::TextKey(_)
                        | tile::FormulaCacheValue::Number(_)
                        | tile::FormulaCacheValue::Boolean(_)
                )
            )
            && may_end_in_literal_if(payload.bytes)
    });
    let mut plan = Conditionals::default();
    let mut capacity = None;
    for (payload, saved) in candidates.clone() {
        let host = payload.coordinate;
        if (saved.owner, saved.row, saved.column) != (payload.owner, host.row, host.column) {
            return Err(Error::InvalidSource { path });
        }
        budget.reserve(budget::Usage {
            lookups: 1,
            transaction_work: as_u64(binary_search_work(changes.len())),
            ..budget::Usage::default()
        })?;
        // The batch replaces this IF cell, so its cached result is not kept.
        if changes
            .binary_search_by_key(&At::new(host.row, host.column), Change::position)
            .is_ok()
        {
            continue;
        }
        let context = FormulaContext::new(
            payload.owner,
            host.row,
            host.column,
            target.native.rows,
            target.native.columns,
        );
        let parsed = authorized_cache_phase(source, budget, path, |limits| {
            let options = DecodeOptions::new(
                limits.wire_bytes,
                limits.wire_fields,
                limits
                    .wire_work
                    .min(limits.formula_work)
                    .min(limits.graph_work),
                limits.nesting.min(32),
                limits.graph_nodes,
                limits.wire_text,
            );
            let (parsed, report) = inspect_literal_if(payload.bytes, context, options)
                .map_err(|error| formula_author::map_codec(error, path))?;
            Ok((
                parsed,
                cache::CacheUsage {
                    wire_bytes: as_u64(report.bytes()),
                    wire_fields: as_u64(report.fields()),
                    wire_work: as_u64(report.work()),
                    wire_text_bytes: as_u64(report.text_bytes()),
                    wire_references: as_u64(report.precedent_count()),
                    formula_nodes: as_u64(report.node_count()),
                    formula_work: as_u64(report.work()),
                    ..cache::CacheUsage::default()
                },
            ))
        })?;
        let Some(parsed) = parsed else { continue };
        budget.reserve(budget::Usage {
            lookups: 3,
            transaction_work: as_u64(
                binary_search_work(changes.len()) + 2 * binary_search_work(table.cell_count()) + 4,
            ),
            ..budget::Usage::default()
        })?;
        let at = At::new(parsed.condition.row(), parsed.condition.column());
        let Ok(index) = changes.binary_search_by_key(&at, Change::position) else {
            continue;
        };
        // A Boolean can belong to a checkbox. Changing its storage type
        // would also require a compatible control and format transition.
        let (old, new) = match (table.get(at), changes[index].input_ref()) {
            (Some(Value::Boolean(old)), Some(Input::Boolean(new))) => (*old, *new),
            (Some(Value::Number(old)), Some(Input::Number(new))) => {
                (old.get() != 0.0, new.get() != 0.0)
            },
            (None | Some(Value::Empty), Some(Input::Number(value))) => (false, value.get() != 0.0),
            (Some(Value::Number(value)), None) => (value.get() != 0.0, false),
            _ => continue,
        };
        let (count, text_count) = *capacity.get_or_insert_with(|| {
            candidates
                .clone()
                .fold((0, 0), |(count, texts), (_, cache)| {
                    let text = matches!(cache.value, Some(tile::FormulaCacheValue::TextKey(_)));
                    (count + 1, texts + usize::from(text))
                })
        });
        // A numeric edit need not switch branches, for example 1 to 2.
        // Still validate the previous cache before certifying that result.
        let select = |flag| {
            if flag {
                parsed.if_true
            } else {
                parsed.if_false
            }
        };
        let (previous, next) = (select(old), select(new));
        let supplied = match (previous, next, saved.value) {
            (
                BranchLiteral::Text(previous),
                BranchLiteral::Text(text),
                Some(tile::FormulaCacheValue::TextKey(old_key)),
            ) => {
                budget.reserve(budget::Usage {
                    transaction_work: as_u64(previous.len()),
                    string_work: as_u64(previous.len()),
                    ..budget::Usage::default()
                })?;
                if !matches!(table.formula_cache(At::new(host.row, host.column)), Some(FormulaCachedValue::Text(value)) if value == previous)
                {
                    return Err(cache_refusal(path));
                }
                if plan.refreshes.is_empty() {
                    plan.refreshes = reserved(text_count, budget, path)?;
                }
                plan.refreshes.push(TextRefresh {
                    coordinate: host,
                    formula: payload.key,
                    old_key,
                    text,
                });
                cache::SuppliedCache::Text(text)
            },
            (
                BranchLiteral::Number(previous),
                BranchLiteral::Number(value),
                Some(tile::FormulaCacheValue::Number(actual)),
            ) if previous.to_bits() == actual.get().to_bits() => cache::SuppliedCache::Number(
                litchi_iwa_common::formula::FiniteF64::new(value)
                    .map_err(|_| cache_refusal(path))?,
            ),
            (
                BranchLiteral::Boolean(previous),
                BranchLiteral::Boolean(value),
                Some(tile::FormulaCacheValue::Boolean(actual)),
            ) if previous == actual => cache::SuppliedCache::Boolean(value),
            _ => return Err(cache_refusal(path)),
        };
        if plan.supplied.is_empty() {
            plan.supplied = reserved(count, budget, path)?;
        }
        plan.supplied.push(cache::AuthoredFormulaCache {
            owner: payload.owner,
            coordinate: host,
            supplied: Some(supplied),
        });
    }
    Ok(plan)
}

// Both the validated formula scan and physical rewrites are in row-major
// order. Require a one-to-one match before publishing any replacement key.
pub(in crate::package::table_cell_edit) fn bind(
    tiles: &mut [PreparedTileCache],
    tile_size: u32,
    refreshes: &[TextRefresh<'_>],
    keys: &[Option<u32>],
    budget: &mut budget::TransactionBudget,
    path: Path,
) -> Result<(), Error> {
    if keys.len() != refreshes.len() {
        return Err(Error::Verification { path });
    }
    let mut pending = refreshes.iter().zip(keys);
    for tile in tiles {
        budget.reserve(budget::Usage {
            transaction_work: as_u64(tile.changes.len()).saturating_add(1),
            ..budget::Usage::default()
        })?;
        for change in &mut tile.changes {
            let tile::PlannedCacheValue::PendingText(value) = &change.value else {
                continue;
            };
            let Some((refresh, Some(new))) = pending.next() else {
                return Err(Error::Verification { path });
            };
            budget.reserve(budget::Usage {
                transaction_work: as_u64(value.len()),
                string_work: as_u64(value.len()),
                ..budget::Usage::default()
            })?;
            if refresh.coordinate.row / tile_size != tile.tile_id
                || refresh.coordinate.row % tile_size != change.row
                || refresh.coordinate.column != change.column
                || refresh.text != value
            {
                return Err(Error::Verification { path });
            }
            change.value =
                tile::PlannedCacheValue::Ready(tile::CacheScalarInput::Text(tile::CacheTextKeys {
                    formula: refresh.formula,
                    old: refresh.old_key,
                    new: *new,
                }));
        }
    }
    if pending.next().is_some() {
        return Err(Error::Verification { path });
    }
    Ok(())
}
