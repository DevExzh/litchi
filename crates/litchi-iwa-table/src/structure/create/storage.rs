//! Fill the row strips and positional header directory of a new empty table.

use litchi_iwa_common::wire::rewrite_repeated_length_delimited_fields;
use litchi_numbers_wire::table_create::{self, fresh};

use super::{Graph, write_fault};
use crate::structure::{
    Fault, FaultLimit, FaultResult, TableLeaf, Working, copy_bytes, map_core, map_wire, new_object,
    put_bytes, references, reserve, wire,
};

const BUCKET_ROWS: u32 = 65_536;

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
        let [message] = working.object(self.model)?.messages.as_slice() else {
            return Err(Fault::Invalid);
        };
        let model = copy_bytes(&message.data)?;
        let store = wire::single_bytes(&model, 4)?.ok_or(Fault::Invalid)?;
        let tiles = wire::single_bytes(store, 3)?.ok_or(Fault::Invalid)?;
        let stride = wire::single_varint(tiles, 2)?.unwrap_or(256);
        let stride = u32::try_from(stride)
            .ok()
            .filter(|&n| n > 0)
            .ok_or(Fault::Invalid)?;
        let strips = rows.div_ceil(stride) as usize;
        let buckets = rows.div_ceil(BUCKET_ROWS) as usize;
        let mut headers = references::identifiers(store, &[1, 2])?;
        if strips == 1 && headers.len() == buckets {
            return Ok(());
        }

        let entries = wire::repeated_bytes(tiles, 1)?;
        let missing = strips.checked_sub(entries.len()).ok_or(Fault::Invalid)?;
        let first = entries.first().ok_or(Fault::Invalid)?;
        let tile = wire::single_reference(first, 2)?.ok_or(Fault::Invalid)?;
        let extra = self.copies(working, tile, fresh::TILE_MESSAGE_TYPE, missing)?;
        let mut ordered = Vec::new();
        reserve(&mut ordered, strips)?;
        ordered.resize_with(strips, Vec::new);
        for entry in &entries {
            let index = wire::single_varint(entry, 1)?.ok_or(Fault::Invalid)?;
            let slot = ordered
                .get_mut(usize::try_from(index).map_err(|_| Fault::Invalid)?)
                .ok_or(Fault::Invalid)?;
            if !slot.is_empty() {
                return Err(Fault::Invalid);
            }
            *slot = copy_bytes(entry)?;
        }
        let mut ids = extra.into_iter();
        let mut tree = Vec::new();
        for (index, entry) in ordered.iter_mut().enumerate() {
            let index = index as u64;
            if entry.is_empty() {
                let id = ids.next().ok_or(Fault::Invalid)?;
                wire::push_varint_field(entry, 1, index)?;
                wire::push_bytes_field(entry, 2, &references::reference_payload(id)?)?;
            }
            let mut node = wire::varint_field(1, index * u64::from(stride))?;
            wire::push_varint_field(&mut node, 2, index)?;
            wire::push_bytes_field(&mut tree, 1, &node)?;
        }
        let tiles = rewrite_repeated_length_delimited_fields(tiles, 1, &ordered)
            .map_err(|error| map_wire(&error))?;
        let mut store = put_bytes(store, 3, &tiles)?;
        store = put_bytes(&store, 9, &tree)?;

        if headers.len() < buckets {
            let first = *headers.first().ok_or(Fault::Invalid)?;
            headers.extend(self.copies(
                working,
                first,
                fresh::HEADER_BUCKET_MESSAGE_TYPE,
                buckets - headers.len(),
            )?);
        } else if headers.len() > buckets {
            // The template itself may span more buckets than the requested grid.
            let column = wire::single_reference(&store, 2)?;
            let (retained, removed) = headers.split_at(buckets);
            for &id in removed {
                if Some(id) == column || retained.contains(&id) || !self.origins.contains_key(&id) {
                    return Err(Fault::Invalid);
                }
                working.remove(id)?;
                self.origins.remove(&id);
                self.inserted.retain(|(other, _)| *other != id);
            }
            headers.truncate(buckets);
        }
        store = references::rewrite(&store, &[1, 2], &headers)?;
        let data = put_bytes(&model, 4, &store)?;
        let declared = table_create::model_references(&data).map_err(write_fault)?;
        let limits = working.archive_limits();
        let object = working.object_mut(self.model)?;
        *object = new_object(
            self.model,
            Some(object),
            fresh::TABLE_MODEL_MESSAGE_TYPE,
            data,
            declared,
            limits,
        )?;
        Ok(())
    }

    // The empty shell already carries the template's storage version and
    // hash function. Append the copies together so archive validation runs once.
    fn copies(
        &mut self,
        working: &mut Working<'_, impl TableLeaf>,
        source: u64,
        kind: u32,
        count: usize,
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
        let bytes = message.data.len().saturating_mul(count);
        if bytes > limits.max_archive_bytes() {
            return Err(Fault::Limit {
                kind: FaultLimit::PayloadBytes,
                observed: bytes as u64,
                maximum: limits.max_archive_bytes() as u64,
            });
        }
        // Additional strips and buckets are private to this model. Like
        // native storage objects they need no independent UUID. Keeping
        // them in the model's component also avoids an external registry
        // edge for every strip in a tall table.
        let component = working.locate(self.model)?.ok_or(Fault::Invalid)?;
        let ids = working.allocate(count)?;
        let template = working.object(source)?;
        let mut copies = Vec::new();
        reserve(&mut copies, count)?;
        for &id in &ids {
            copies.push(new_object(
                id,
                Some(template),
                kind,
                copy_bytes(&template.messages[0].data)?,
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
            self.inserted.push((id, component.clone()));
        }
        Ok(ids)
    }
}
