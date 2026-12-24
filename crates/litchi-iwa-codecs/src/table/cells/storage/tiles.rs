use super::{
    Budget, CellSpans, DecodeError, DecodeOptions, DecodeReport, StorageVisitor,
    TileReferenceRecord, canonical_bool, canonical_u32, decode_reference, next_field, set_once,
};
use litchi_iwa_protos::buffa_numbers_table_cell_storage_generated::LitchiIwaTableCellProjection as projection;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TileStorageSnapshot {
    tile_size: Option<u32>,
    should_use_wide_rows: Option<bool>,
}
impl TileStorageSnapshot {
    #[must_use]
    pub const fn tile_size(self) -> Option<u32> {
        self.tile_size
    }
    #[must_use]
    pub const fn should_use_wide_rows(self) -> Option<bool> {
        self.should_use_wide_rows
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TileSnapshot {
    max_column: u32,
    max_row: u32,
    num_cells: u32,
    num_rows: u32,
    storage_version: Option<u32>,
    last_saved_in_bnc: Option<bool>,
    should_use_wide_rows: Option<bool>,
}
impl TileSnapshot {
    #[must_use]
    pub const fn max_column(self) -> u32 {
        self.max_column
    }
    #[must_use]
    pub const fn max_row(self) -> u32 {
        self.max_row
    }
    #[must_use]
    pub const fn num_cells(self) -> u32 {
        self.num_cells
    }
    #[must_use]
    pub const fn num_rows(self) -> u32 {
        self.num_rows
    }
    #[must_use]
    pub const fn storage_version(self) -> Option<u32> {
        self.storage_version
    }
    #[must_use]
    pub const fn last_saved_in_bnc(self) -> Option<bool> {
        self.last_saved_in_bnc
    }
    #[must_use]
    pub const fn should_use_wide_rows(self) -> Option<bool> {
        self.should_use_wide_rows
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub struct TileRowInfoSnapshot<'source> {
    tile_row_index: u32,
    cell_count: u32,
    cell_storage_buffer_pre_bnc: &'source [u8],
    cell_offsets_pre_bnc: &'source [u8],
    storage_version: Option<u32>,
    cell_storage_buffer: Option<&'source [u8]>,
    cell_offsets: Option<&'source [u8]>,
    has_wide_offsets: Option<bool>,
}
impl<'source> TileRowInfoSnapshot<'source> {
    #[must_use]
    pub const fn tile_row_index(self) -> u32 {
        self.tile_row_index
    }
    #[must_use]
    pub const fn cell_count(self) -> u32 {
        self.cell_count
    }
    #[must_use]
    pub const fn cell_storage_buffer_pre_bnc(self) -> &'source [u8] {
        self.cell_storage_buffer_pre_bnc
    }
    #[must_use]
    pub const fn cell_offsets_pre_bnc(self) -> &'source [u8] {
        self.cell_offsets_pre_bnc
    }
    #[must_use]
    pub const fn storage_version(self) -> Option<u32> {
        self.storage_version
    }
    #[must_use]
    pub const fn cell_storage_buffer(self) -> Option<&'source [u8]> {
        self.cell_storage_buffer
    }
    #[must_use]
    pub const fn cell_offsets(self) -> Option<&'source [u8]> {
        self.cell_offsets
    }
    #[must_use]
    pub const fn has_wide_offsets(self) -> Option<bool> {
        self.has_wide_offsets
    }

    /// Return the active cell storage and offset buffers.
    ///
    /// A native row is usable through the modern pair only when both modern
    /// fields are present.  Otherwise the reader falls back to the complete
    /// pre-BNC pair, matching the package readers' compatibility rule.
    #[must_use]
    pub const fn cell_storage_and_offsets(self) -> (&'source [u8], &'source [u8]) {
        match (self.cell_storage_buffer, self.cell_offsets) {
            (Some(storage), Some(offsets)) => (storage, offsets),
            _ => (self.cell_storage_buffer_pre_bnc, self.cell_offsets_pre_bnc),
        }
    }

    /// Validate this row's offset table and return its allocation-free cell
    /// spans.
    ///
    /// The returned report reserves the complete validation pass and one
    /// subsequent borrowed traversal (either [`CellSpans::iter`] or
    /// [`CellSpans::get`]) before any offset is inspected.  Callers can merge
    /// it into their operation budget before consuming the spans.  Structural
    /// validation is complete before the first span can be yielded.
    pub fn cell_spans(
        self,
        column_count: usize,
        options: DecodeOptions,
    ) -> Result<(CellSpans<'source>, DecodeReport), DecodeError> {
        let (storage, offsets) = self.cell_storage_and_offsets();
        CellSpans::parse(
            offsets,
            storage.len(),
            self.has_wide_offsets.unwrap_or(false),
            usize::try_from(self.cell_count).map_err(|_conversion| DecodeError::invalid())?,
            column_count,
            options,
        )
    }
}

pub fn decode_tile_storage(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TileStorageSnapshot, DecodeError> {
    Ok(decode_tile_storage_with_report(source, options)?.0)
}

pub fn decode_tile_storage_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TileStorageSnapshot, DecodeReport), DecodeError> {
    decode_tile_storage_with_visitor(source, options, &mut ())
}

pub fn decode_tile_storage_with_visitor(
    source: &[u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(TileStorageSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_tile_storage_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

pub(super) fn decode_tile_storage_in(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
    visitor: &mut dyn StorageVisitor,
) -> Result<TileStorageSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut tile_size = None;
    let mut should_use_wide_rows = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => {
                let raw = field.bytes()?;
                budget.message(raw, child_depth)?;
                let reference_depth = child_depth
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?;
                let mut tile_id = None;
                let mut reference = None;
                let mut record = raw;
                while let Some(record_field) = next_field(&mut record, budget, child_depth)? {
                    match record_field.number {
                        1 => set_once(&mut tile_id, canonical_u32(record_field.varint()?)?)?,
                        2 => {
                            let payload = record_field.bytes()?;
                            set_once(
                                &mut reference,
                                decode_reference(payload, budget, reference_depth)?,
                            )?;
                        },
                        _ => {},
                    }
                }
                visitor.visit_tile_reference(TileReferenceRecord {
                    raw,
                    tile_id: tile_id.ok_or_else(DecodeError::invalid)?,
                    reference: reference.ok_or_else(DecodeError::invalid)?,
                })?;
            },
            2 => set_once(&mut tile_size, canonical_u32(field.varint()?)?)?,
            3 => set_once(&mut should_use_wide_rows, canonical_bool(field.varint()?)?)?,
            _ => {},
        }
    }
    let snapshot = TileStorageSnapshot {
        tile_size,
        should_use_wide_rows,
    };
    budget.message(source, depth)?;
    let view: projection::TileStorageArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.tile_size != snapshot.tile_size
        || view.should_use_wide_rows != snapshot.should_use_wide_rows
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_tile(source: &[u8], options: DecodeOptions) -> Result<TileSnapshot, DecodeError> {
    Ok(decode_tile_with_report(source, options)?.0)
}

pub fn decode_tile_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TileSnapshot, DecodeReport), DecodeError> {
    decode_tile_with_visitor(source, options, &mut ())
}

pub fn decode_tile_with_visitor(
    source: &[u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(TileSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_tile_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

fn decode_tile_in(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
    visitor: &mut dyn StorageVisitor,
) -> Result<TileSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut max_column = None;
    let mut max_row = None;
    let mut num_cells = None;
    let mut num_rows = None;
    let mut storage_version = None;
    let mut last_saved_in_bnc = None;
    let mut should_use_wide_rows = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut max_column, canonical_u32(field.varint()?)?)?,
            2 => set_once(&mut max_row, canonical_u32(field.varint()?)?)?,
            3 => set_once(&mut num_cells, canonical_u32(field.varint()?)?)?,
            4 => set_once(&mut num_rows, canonical_u32(field.varint()?)?)?,
            5 => {
                let row = decode_tile_row_info_in(field.bytes()?, budget, child_depth)?;
                visitor.visit_tile_row(row)?;
            },
            6 => set_once(&mut storage_version, canonical_u32(field.varint()?)?)?,
            7 => set_once(&mut last_saved_in_bnc, canonical_bool(field.varint()?)?)?,
            8 => set_once(&mut should_use_wide_rows, canonical_bool(field.varint()?)?)?,
            _ => {},
        }
    }
    let snapshot = TileSnapshot {
        max_column: max_column.ok_or_else(DecodeError::invalid)?,
        max_row: max_row.ok_or_else(DecodeError::invalid)?,
        num_cells: num_cells.ok_or_else(DecodeError::invalid)?,
        num_rows: num_rows.ok_or_else(DecodeError::invalid)?,
        storage_version,
        last_saved_in_bnc,
        should_use_wide_rows,
    };
    budget.message(source, depth)?;
    let view: projection::TileArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.max_column != snapshot.max_column
        || view.max_row != snapshot.max_row
        || view.num_cells != snapshot.num_cells
        || view.num_rows != snapshot.num_rows
        || view.storage_version != snapshot.storage_version
        || view.last_saved_in_bnc != snapshot.last_saved_in_bnc
        || view.should_use_wide_rows != snapshot.should_use_wide_rows
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_tile_row_info(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TileRowInfoSnapshot<'_>, DecodeError> {
    Ok(decode_tile_row_info_with_report(source, options)?.0)
}

pub fn decode_tile_row_info_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TileRowInfoSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_tile_row_info_in(source, &mut budget, 1)?;
    Ok((snapshot, budget.report()))
}

fn decode_tile_row_info_in<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<TileRowInfoSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let mut tile_row_index = None;
    let mut cell_count = None;
    let mut pre_bnc_buffer = None;
    let mut pre_bnc_offsets = None;
    let mut storage_version = None;
    let mut buffer = None;
    let mut offsets = None;
    let mut has_wide_offsets = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut tile_row_index, canonical_u32(field.varint()?)?)?,
            2 => set_once(&mut cell_count, canonical_u32(field.varint()?)?)?,
            3 => set_once(&mut pre_bnc_buffer, field.bytes()?)?,
            4 => set_once(&mut pre_bnc_offsets, field.bytes()?)?,
            5 => set_once(&mut storage_version, canonical_u32(field.varint()?)?)?,
            6 => set_once(&mut buffer, field.bytes()?)?,
            7 => set_once(&mut offsets, field.bytes()?)?,
            8 => set_once(&mut has_wide_offsets, canonical_bool(field.varint()?)?)?,
            _ => {},
        }
    }
    let snapshot = TileRowInfoSnapshot {
        tile_row_index: tile_row_index.ok_or_else(DecodeError::invalid)?,
        cell_count: cell_count.ok_or_else(DecodeError::invalid)?,
        cell_storage_buffer_pre_bnc: pre_bnc_buffer.ok_or_else(DecodeError::invalid)?,
        cell_offsets_pre_bnc: pre_bnc_offsets.ok_or_else(DecodeError::invalid)?,
        storage_version,
        cell_storage_buffer: buffer,
        cell_offsets: offsets,
        has_wide_offsets,
    };
    budget.message(source, depth)?;
    let view: projection::TileRowInfoArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.tile_row_index != snapshot.tile_row_index
        || view.cell_count != snapshot.cell_count
        || view.cell_storage_buffer_pre_bnc != snapshot.cell_storage_buffer_pre_bnc
        || view.cell_offsets_pre_bnc != snapshot.cell_offsets_pre_bnc
        || view.storage_version != snapshot.storage_version
        || view.cell_storage_buffer != snapshot.cell_storage_buffer
        || view.cell_offsets != snapshot.cell_offsets
        || view.has_wide_offsets != snapshot.has_wide_offsets
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}
