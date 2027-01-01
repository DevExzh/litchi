//! Fill row strips and header buckets on a new or growing table.

use litchi_numbers_wire::table_create::{self, fresh};

use super::{Graph, RowStorage, write_fault};
use crate::structure::metadata::{self, Transition};
use crate::structure::{
    Fault, FaultLimit, FaultResult, TableLeaf, Working, copy_bytes, map_core, new_object,
    references, reserve, wire,
};

impl Graph {
    /// Complete a newly built empty grid before attaching it to its parent.
    /// A sparse scalar write can allocate a strip, but a string or formula
    /// needs the strip and its list changes in the same transaction.
    ///
    /// # Errors
    ///
    /// Returns a structural fault for inconsistent storage links or resource limits.
    pub fn complete_storage(
        &mut self,
        working: &mut Working<'_, impl TableLeaf>,
        rows: u32,
    ) -> FaultResult<()> {
        populate(working, self.model, rows, Some(self), None).map(|_| ())
    }
}

/// Supply missing row strips and header buckets beside the original objects.
/// Existing cell payloads, references and header versions stay in place.
///
/// # Errors
///
/// Returns a structural fault for invalid storage or exhausted package limits.
pub fn extend_storage(
    working: &mut Working<'_, impl TableLeaf>,
    model: u64,
    rows: u32,
    transition: &mut Transition,
) -> FaultResult<usize> {
    populate(working, model, rows, None, Some(transition))
}

fn populate(
    working: &mut Working<'_, impl TableLeaf>,
    model_id: u64,
    rows: u32,
    mut graph: Option<&mut Graph>,
    transition: Option<&mut Transition>,
) -> FaultResult<usize> {
    let [message] = working.object(model_id)?.messages.as_slice() else {
        return Err(Fault::Invalid);
    };
    if message.type_ != fresh::TABLE_MODEL_MESSAGE_TYPE {
        return Err(Fault::Invalid);
    }
    let model = copy_bytes(&message.data)?;
    let mut grid = RowStorage::read(&model, rows)?;
    let buckets = grid.buckets;
    let [(tile, missing), (header, additional)] = grid.missing();
    if missing == 0
        && additional == 0
        && (graph.is_none() || (grid.strips == 1 && grid.headers.len() == buckets))
    {
        return Ok(0);
    }
    let extra = copies(
        working,
        tile,
        fresh::TILE_MESSAGE_TYPE,
        missing,
        model_id,
        graph.as_deref_mut(),
    )?;
    let added_headers = copies(
        working,
        header,
        fresh::HEADER_BUCKET_MESSAGE_TYPE,
        additional,
        model_id,
        graph.as_deref_mut(),
    )?;
    if let Some(graph) = graph.as_deref_mut()
        && grid.headers.len() > buckets
    {
        // The template itself may span more buckets than the requested grid.
        let column = wire::single_reference(grid.store, 2)?;
        let (retained, removed) = grid.headers.split_at(buckets);
        for &id in removed {
            if Some(id) == column || retained.contains(&id) || !graph.origins.contains_key(&id) {
                return Err(Fault::Invalid);
            }
            working.remove(id)?;
            graph.origins.remove(&id);
            graph.inserted.retain(|(other, _)| *other != id);
        }
        grid.headers.truncate(buckets);
    }
    let data = grid.fill(&extra, &added_headers, graph.is_none())?;
    if let Some(transition) = transition {
        if let Some(registry) = metadata::registry(working)? {
            let component = |id| -> FaultResult<u64> {
                let name = working.locate(id)?.ok_or(Fault::Invalid)?;
                Ok(registry.component_for_entry(&name)?.identifier)
            };
            let source = component(model_id)?;
            for ids in [&extra, &added_headers] {
                if let Some(&first) = ids.first() {
                    let target = component(first)?;
                    for &id in ids {
                        transition.reference(&registry, source, target, id)?;
                    }
                }
            }
        }
        let limits = working.archive_limits();
        let object = working.object_mut(model_id)?;
        if !added_headers.is_empty() {
            references::replace(
                object,
                0,
                data.clone(),
                &[],
                &added_headers,
                &[4, 1, 2],
                limits,
            )?;
        }
        if !extra.is_empty() {
            references::replace(object, 0, data, &[], &extra, &[4, 3, 1, 2], limits)?;
        }
        return Ok(extra.len() + added_headers.len());
    }
    let declared = table_create::model_references(&data).map_err(write_fault)?;
    let limits = working.archive_limits();
    let object = working.object_mut(model_id)?;
    *object = new_object(
        model_id,
        Some(object),
        fresh::TABLE_MODEL_MESSAGE_TYPE,
        data,
        declared,
        limits,
    )?;
    Ok(extra.len() + added_headers.len())
}

// The empty shell already carries the template's storage version and
// hash function. Append the copies together so archive validation runs once.
fn copies(
    working: &mut Working<'_, impl TableLeaf>,
    source: u64,
    kind: u32,
    count: usize,
    model: u64,
    mut graph: Option<&mut Graph>,
) -> FaultResult<Vec<u64>> {
    if count == 0 {
        return Ok(Vec::new());
    }
    let limits = working.archive_limits();
    if count > limits.max_objects() {
        return Err(Fault::Limit {
            kind: FaultLimit::Identifiers,
            observed: count as u64,
            maximum: limits.max_objects() as u64,
        });
    }
    let template = working.object(source)?;
    let [message] = template.messages.as_slice() else {
        return Err(Fault::Invalid);
    };
    if message.type_ != kind {
        return Err(Fault::Invalid);
    }
    let component = working.locate(source)?.ok_or(Fault::Invalid)?;
    let payload = if graph.is_none() {
        let role = if kind == fresh::TILE_MESSAGE_TYPE {
            table_create::Role::Tile
        } else {
            table_create::Role::Header
        };
        table_create::empty_storage(role, &message.data, 0, 0, model).map_err(write_fault)?
    } else {
        copy_bytes(&message.data)?
    };
    let bytes = payload.len().saturating_mul(count);
    if bytes > limits.max_archive_bytes() {
        return Err(Fault::Limit {
            kind: FaultLimit::PayloadBytes,
            observed: bytes as u64,
            maximum: limits.max_archive_bytes() as u64,
        });
    }
    let ids = working.allocate(count)?;
    let template = working.object(source)?;
    let mut copies = Vec::new();
    reserve(&mut copies, count)?;
    for &id in &ids {
        copies.push(new_object(
            id,
            Some(template),
            kind,
            copy_bytes(&payload)?,
            Vec::new(),
            limits,
        )?);
    }
    working
        .archive_mut(&component)?
        .append_objects(copies, limits)
        .map_err(|e| map_core(&e))?;
    for &id in &ids {
        working.inserted.insert(id, component.clone());
        if let Some(graph) = graph.as_deref_mut() {
            graph.inserted.push((id, component.clone()));
        }
    }
    Ok(ids)
}
