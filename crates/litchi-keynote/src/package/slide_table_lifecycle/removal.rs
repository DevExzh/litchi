//! Delete a slide table and the storage and calculation objects it owns.

use super::{
    Commit, Error, Package, Published, Refusal, SLIDE_MESSAGE_TYPE, SlideSelector, TableSelector,
    Transition, Working, core, metadata, references, select, slide_table_names, unique_message,
    wire_limits,
};
use crate::package::structure::{StructureError, detach};
use litchi_iwa_table::structure::budget::WireBudget;
use litchi_iwa_table::structure::collect::{Census, verify_removed};
use litchi_iwa_table::structure::plan::{
    DeletionObjectIndex, GraphPlan, ObjectRemoval, RemovalPlan,
};
use litchi_iwa_table::structure::{formula, reserve};
use std::collections::BTreeSet;
use std::num::NonZeroU64;

impl Package {
    /// Remove one slide table and its private storage as a reversible edit.
    ///
    /// Table positions follow the stacking order from back to front.
    ///
    /// # Errors
    ///
    /// Returns a selection error for a missing or ambiguous target and
    /// refuses the edit if another object still needs the table.
    pub fn remove_slide_table(
        &self,
        slide: SlideSelector<'_>,
        table: TableSelector,
    ) -> Result<Commit, Error> {
        commit(self, &select(self, slide, table)?)
    }
}

pub(super) fn commit(source: &Package, target: &core::Target) -> Result<Commit, Error> {
    let slide = target.slide.identifier;
    let mut expected = slide_table_names(source, slide)?;
    let position = target.table_position.get();
    if position >= expected.len() {
        return Err(Error::InvalidSource);
    }
    expected.remove(position);
    let published = remove(source, target)?;
    if slide_table_names(&published.package, slide)? != expected {
        return Err(Error::Verification);
    }
    Commit::new(source, published)
}

/// Remove the selected table's private graph and formula owners and detach
/// it from its slide.
fn remove(source: &Package, target: &core::Target) -> Result<Published<Package>, Error> {
    let slide = target.slide.identifier;
    let info = target.table_info.identifier;
    let mut working = Working::new(source)?;
    let census = Census::new(&working)?;
    let wire = wire_limits(source)?;
    let object = working.object(slide)?;
    let slide_index = unique_message(object, &[SLIDE_MESSAGE_TYPE])?;
    let registry = metadata::registry(&working)?;
    let uuid = registry
        .as_ref()
        .and_then(|r| r.uuids.iter().find(|item| item.object == info))
        .map(|item| crate::package::structure::metadata::Uuid {
            lower: item.uuid.lower(),
            upper: item.uuid.upper(),
        });
    let removal = detach::plan(
        source,
        None,
        slide,
        &object.messages[slide_index].data,
        info,
        uuid,
        wire,
    )
    .map_err(detach_error)?;
    let closure = census.private_closure(&working, &removal.roots)?;

    // The CalculationEngine owners of the removed contexts.
    let index = DeletionObjectIndex::new(source)?;
    let mut graph = GraphPlan {
        index,
        removals: RemovalPlan::default(),
    };
    reserve(&mut graph.removals.object_removals, closure.len())?;
    reserve(&mut graph.removals.formula_contexts, closure.len())?;
    for identifier in &closure {
        let nonzero = NonZeroU64::new(*identifier).ok_or(Error::InvalidSource)?;
        let location = graph.index.get(nonzero).ok_or(Error::InvalidSource)?;
        graph.removals.object_removals.push(ObjectRemoval {
            component_index: location.component_index,
            object_index: location.object_index,
            identifier: nonzero,
        });
        graph.removals.formula_contexts.push(nonzero);
    }
    let mut budget = WireBudget::new(source.source_bytes().len());
    let formula = formula::prepare(source, &graph, &mut budget)?;
    let mut removed: BTreeSet<u64> = closure;
    for removal in &formula.removals.object_removals {
        removed.insert(removal.identifier.get());
    }
    let mut detached = Vec::new();
    reserve(&mut detached, removal.roots.len())?;
    detached.extend(removal.roots.iter().map(|&id| (slide, id)));
    for edit in &formula.removals.message_edits {
        reserve(&mut detached, edit.remove_object_references.len())?;
        for referenced in &edit.remove_object_references {
            detached.push((edit.object_identifier.get(), referenced.get()));
        }
    }
    census.require_detached(&removed, &detached)?;

    let limits = working.archive_limits();
    if let Some((node, events)) = removal.cache {
        detach::update_cache(working.object_mut(node)?, events, wire, limits)
            .map_err(detach_error)?;
    }
    references::replace(
        working.object_mut(slide)?,
        slide_index,
        removal.data,
        &removal.roots,
        &[],
        &[],
        limits,
    )?;
    // The CalculationEngine edits.
    for edit in formula.removals.message_edits {
        if !edit.remove_data_references.is_empty()
            || removed.contains(&edit.object_identifier.get())
        {
            return Err(Error::InvalidSource);
        }
        let object = working.object_mut(edit.object_identifier.get())?;
        if object
            .messages
            .get(edit.message_index)
            .map(|message| message.type_)
            != Some(edit.message_type)
        {
            return Err(Error::InvalidSource);
        }
        let mut pruned = Vec::new();
        reserve(&mut pruned, edit.remove_object_references.len())?;
        for identifier in &edit.remove_object_references {
            pruned.push(identifier.get());
        }
        references::replace(
            object,
            edit.message_index,
            edit.data,
            &pruned,
            &[],
            &[],
            limits,
        )?;
    }
    let mut removed_list = Vec::new();
    reserve(&mut removed_list, removed.len())?;
    removed_list.extend(removed.iter().copied());
    let mut transition = Transition::default();
    if let Some(registry) = registry {
        transition.remove_objects(&registry, &removed_list)?;
    }
    // A removed suffix of the identifier space lowers the watermark, as the
    // host editor releases it.
    transition.release_suffix(&removed_list)?;
    for identifier in &removed_list {
        working.remove(*identifier)?;
    }
    let published = working.publish(&transition)?;
    verify_removed(&published.package, &removed)?;
    Ok(published)
}

fn detach_error(error: StructureError) -> Error {
    match error {
        StructureError::UnsupportedContent(_) => Error::Refused(Refusal::UnsupportedDependency),
        StructureError::Allocation(amount) => Error::Allocation { amount },
        StructureError::Limit {
            observed, maximum, ..
        } => Error::Limit {
            kind: super::LimitKind::PayloadBytes,
            observed,
            maximum,
        },
        _ => Error::InvalidSource,
    }
}
