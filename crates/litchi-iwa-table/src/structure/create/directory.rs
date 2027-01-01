//! The row-storage directory shared by the table creation and growth paths.

use crate::structure::{
    Fault, FaultResult, copy_bytes, map_wire, put_bytes, references, reserve, wire,
};
use litchi_iwa_common::wire::rewrite_repeated_length_delimited_fields;

const BUCKET_ROWS: u32 = 65_536;

/// A table's stored row strips and positional row header buckets.
pub struct RowStorage<'a> {
    model: &'a [u8],
    pub(super) store: &'a [u8],
    tiles: &'a [u8],
    entries: Vec<&'a [u8]>,
    pub(super) headers: Vec<u64>,
    stride: u32,
    pub(super) strips: usize,
    pub(super) buckets: usize,
    tile: u64,
}

impl<'a> RowStorage<'a> {
    /// Read a table model's directory for the requested row count.
    ///
    /// # Errors
    ///
    /// Returns a structural fault for malformed links or resource limits.
    pub fn read(model: &'a [u8], rows: u32) -> FaultResult<Self> {
        let store = wire::single_bytes(model, 4)?.ok_or(Fault::Invalid)?;
        let tiles = wire::single_bytes(store, 3)?.ok_or(Fault::Invalid)?;
        let stride = wire::single_varint(tiles, 2)?.unwrap_or(256);
        let stride = u32::try_from(stride)
            .ok()
            .filter(|&n| n > 0)
            .ok_or(Fault::Invalid)?;
        let strips = rows.div_ceil(stride) as usize;
        let buckets = rows.div_ceil(BUCKET_ROWS) as usize;
        let headers = references::identifiers(store, &[1, 2])?;

        let entries = wire::repeated_bytes(tiles, 1)?;
        if entries.len() > strips || headers.is_empty() {
            return Err(Fault::Invalid);
        }

        let first = entries.first().ok_or(Fault::Invalid)?;
        let tile = wire::single_reference(first, 2)?.ok_or(Fault::Invalid)?;

        Ok(Self {
            model,
            store,
            tiles,
            entries,
            headers,
            stride,
            strips,
            buckets,
            tile,
        })
    }

    /// The template identifier and required copies for tiles, then headers.
    pub fn missing(&self) -> [(u64, usize); 2] {
        [
            (self.tile, self.strips - self.entries.len()),
            (
                self.headers[0],
                self.buckets.saturating_sub(self.headers.len()),
            ),
        ]
    }

    /// Fill gaps with the supplied tile and bucket identifiers.
    ///
    /// # Errors
    ///
    /// Returns a structural fault for inconsistent storage or allocation limits.
    pub fn fill(
        self,
        extra: &[u64],
        added_headers: &[u64],
        keep_tree: bool,
    ) -> FaultResult<Vec<u8>> {
        let [(_, missing), (_, buckets)] = self.missing();
        if extra.len() != missing || added_headers.len() != buckets {
            return Err(Fault::Invalid);
        }
        let Self {
            model,
            store,
            tiles,
            entries,
            mut headers,
            stride,
            strips,
            ..
        } = self;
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
        let mut ids = extra.iter().copied();
        let old_tree = wire::single_bytes(store, 9)?.unwrap_or_default();
        let mut starts = Vec::new();
        reserve(&mut starts, strips)?;
        starts.resize_with(strips, Vec::new);
        if keep_tree {
            for node in wire::repeated_bytes(old_tree, 1)? {
                let key = wire::single_varint(node, 2)?.ok_or(Fault::Unsupported)?;
                let slot = starts
                    .get_mut(usize::try_from(key).map_err(|_| Fault::Invalid)?)
                    .ok_or(Fault::Unsupported)?;
                if !slot.is_empty()
                    || wire::single_varint(node, 1)? != key.checked_mul(u64::from(stride))
                {
                    return Err(Fault::Unsupported);
                }
                *slot = copy_bytes(node)?;
            }
        }
        for (index, entry) in ordered.iter_mut().enumerate() {
            let start = &mut starts[index];
            let index = index as u64;
            if entry.is_empty() {
                let id = ids.next().ok_or(Fault::Invalid)?;
                wire::push_varint_field(entry, 1, index)?;
                wire::push_bytes_field(entry, 2, &references::reference_payload(id)?)?;
            }
            if start.is_empty() {
                wire::push_varint_field(start, 1, index * u64::from(stride))?;
                wire::push_varint_field(start, 2, index)?;
            }
        }
        let tiles = rewrite_repeated_length_delimited_fields(tiles, 1, &ordered)
            .map_err(|error| map_wire(&error))?;
        let mut store = put_bytes(store, 3, &tiles)?;
        let tree = rewrite_repeated_length_delimited_fields(old_tree, 1, &starts)
            .map_err(|e| map_wire(&e))?;
        store = put_bytes(&store, 9, &tree)?;

        headers.extend_from_slice(added_headers);
        store = references::rewrite(&store, &[1, 2], &headers)?;
        put_bytes(model, 4, &store)
    }
}
