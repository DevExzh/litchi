//! Delete a slide table and the storage and calculation objects it owns.

use crate::package::structure::wire::{self, Fields, LENGTH_DELIMITED};
use litchi_iwa_common::WireLimits;
use litchi_iwa_table::structure::budget::WireBudget;
use litchi_iwa_table::structure::collect::{Census, verify_removed};
use litchi_iwa_table::structure::plan::{
    DeletionObjectIndex, GraphPlan, ObjectRemoval, RemovalPlan,
};
use litchi_iwa_table::structure::{copy_bytes, formula, reserve};
use std::collections::BTreeSet;
use std::num::NonZeroU64;

use super::{
    DRAWABLES_Z_ORDER, Error, OWNED_DRAWABLES, Package, Published, SLIDE_MESSAGE_TYPE, Transition,
    Working, core, metadata, reference, references, unique_message, wire_limits,
};

/// `KN.SlideArchive.sage_tag_to_info_map`.
const TEMPLATE_TAGS: u32 = 28;
/// `KN.SlideArchive.SageTagMapEntry.info`.
const TEMPLATE_TAG_INFO: u32 = 2;
/// `KN.SlideArchive.instructional_text_map`.
const INSTRUCTIONAL_TEXT: u32 = 45;
/// `KN.InstructionalTextMap.instructional_text_for_infos`.
const INSTRUCTIONAL_TEXT_ENTRIES: u32 = 1;
/// `KN.InstructionalTextMap.InstructionalTextMapEntry.info`.
const INSTRUCTIONAL_TEXT_INFO: u32 = 1;

/// Remove the selected table's private graph and formula owners and detach
/// it from its slide.
pub(super) fn remove(source: &Package, target: &core::Target) -> Result<Published<Package>, Error> {
    let slide = target.slide.identifier;
    let info = target.table_info.identifier;
    let mut working = Working::new(source)?;
    let census = Census::new(&working)?;
    let closure = census.private_closure(&working, &[info])?;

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
    reserve(&mut detached, 1)?;
    detached.push((slide, info));
    for edit in &formula.removals.message_edits {
        reserve(&mut detached, edit.remove_object_references.len())?;
        for referenced in &edit.remove_object_references {
            detached.push((edit.object_identifier.get(), referenced.get()));
        }
    }
    census.require_detached(&removed, &detached)?;

    detach(&mut working, wire_limits(source)?, slide, info)?;
    // The CalculationEngine edits.
    let limits = working.archive_limits();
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
    if let Some(registry) = metadata::registry(&working)? {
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

/// Whether message `entry` references `info` in field `number`.
fn names_info(entry: &[u8], number: u32, info: u64, wire: WireLimits) -> Result<bool, Error> {
    Ok(reference(entry, number, wire)? == Some(info))
}

/// The entries of repeated message field `number` that do not reference
/// `info` in their field `entry_number` (`None`: the entry is a reference),
/// and how many did.
fn kept_entries(
    fields: &Fields,
    number: u32,
    entry_number: Option<u32>,
    info: u64,
    wire: WireLimits,
) -> Result<(Vec<Vec<u8>>, usize), Error> {
    let invalid = |_| Error::InvalidSource;
    let mut kept = Vec::new();
    let mut dropped = 0;
    for field in fields.all(number) {
        let entry = field.message().map_err(invalid)?;
        let names = match entry_number {
            Some(entry_number) => names_info(entry, entry_number, info, wire)?,
            None => wire::reference_identifier(entry, wire).map_err(invalid)? == info,
        };
        if names {
            dropped += 1;
        } else {
            kept.try_reserve(1)
                .map_err(|_| Error::Allocation { amount: 1 })?;
            kept.push(copy_bytes(entry).map_err(Error::from)?);
        }
    }
    Ok((kept, dropped))
}

/// Detach `info` from the slide's owned drawables and z-order (each must
/// list it once) and drop the template-tag and instructional-text entries
/// that name it (host `patch_slide_drawable_references`).
fn detach(
    working: &mut Working<'_, Package>,
    wire: WireLimits,
    slide: u64,
    info: u64,
) -> Result<(), Error> {
    let invalid = |_| Error::InvalidSource;
    let limits = working.archive_limits();
    let object = working.object(slide)?;
    let index = unique_message(object, &[SLIDE_MESSAGE_TYPE])?;
    let mut fields = Fields::parse(&object.messages[index].data, wire).map_err(invalid)?;
    for number in [OWNED_DRAWABLES, DRAWABLES_Z_ORDER] {
        let (kept, dropped) = kept_entries(&fields, number, None, info, wire)?;
        if dropped != 1 {
            return Err(Error::InvalidSource);
        }
        fields.replace_all(number, LENGTH_DELIMITED, &kept);
    }
    let (kept, dropped) =
        kept_entries(&fields, TEMPLATE_TAGS, Some(TEMPLATE_TAG_INFO), info, wire)?;
    if dropped != 0 {
        fields.replace_all(TEMPLATE_TAGS, LENGTH_DELIMITED, &kept);
    }
    if let Some(map) = fields.unique(INSTRUCTIONAL_TEXT).map_err(invalid)? {
        let mut map = Fields::parse(map.message().map_err(invalid)?, wire).map_err(invalid)?;
        let (kept, dropped) = kept_entries(
            &map,
            INSTRUCTIONAL_TEXT_ENTRIES,
            Some(INSTRUCTIONAL_TEXT_INFO),
            info,
            wire,
        )?;
        if dropped != 0 {
            map.replace_all(INSTRUCTIONAL_TEXT_ENTRIES, LENGTH_DELIMITED, &kept);
            fields.set_message(INSTRUCTIONAL_TEXT, &map.encode());
        }
    }
    let data = fields.encode();
    let object = working.object_mut(slide)?;
    references::replace(object, index, data, &[info], &[], &[], limits)?;
    Ok(())
}
