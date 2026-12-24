use super::{
    Budget, DecodeError, DecodeOptions, DecodeReport, HeaderRecord, ReferenceRecord,
    ReferenceSnapshot, StorageVisitor, canonical_u32, decode_reference,
    decode_reference_compatibility, next_field, set_once,
};
use litchi_iwa_protos::buffa_numbers_table_cell_storage_generated::LitchiIwaTableCellProjection as projection;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct HeaderStorageSnapshot {
    bucket_hash_function: u32,
}
impl HeaderStorageSnapshot {
    #[must_use]
    pub const fn bucket_hash_function(self) -> u32 {
        self.bucket_hash_function
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct HeaderStorageBucketSnapshot {
    bucket_hash_function: u32,
}
impl HeaderStorageBucketSnapshot {
    #[must_use]
    pub const fn bucket_hash_function(self) -> u32 {
        self.bucket_hash_function
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct HeaderSnapshot {
    index: u32,
    size_bits: u32,
    hiding_state: u32,
    number_of_cells: u32,
    cell_style: Option<ReferenceSnapshot>,
    text_style: Option<ReferenceSnapshot>,
}
impl HeaderSnapshot {
    #[must_use]
    pub const fn index(self) -> u32 {
        self.index
    }
    #[must_use]
    pub const fn size_bits(self) -> u32 {
        self.size_bits
    }
    #[must_use]
    pub const fn hiding_state(self) -> u32 {
        self.hiding_state
    }
    #[must_use]
    pub const fn number_of_cells(self) -> u32 {
        self.number_of_cells
    }
    #[must_use]
    pub const fn cell_style(self) -> Option<ReferenceSnapshot> {
        self.cell_style
    }
    #[must_use]
    pub const fn text_style(self) -> Option<ReferenceSnapshot> {
        self.text_style
    }
}

pub fn decode_header_storage(
    source: &[u8],
    options: DecodeOptions,
) -> Result<HeaderStorageSnapshot, DecodeError> {
    Ok(decode_header_storage_with_report(source, options)?.0)
}

pub fn decode_header_storage_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(HeaderStorageSnapshot, DecodeReport), DecodeError> {
    decode_header_storage_with_visitor(source, options, &mut ())
}

pub fn decode_header_storage_with_visitor(
    source: &[u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(HeaderStorageSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_header_storage_in(source, &mut budget, 1, visitor, false)?;
    Ok((snapshot, budget.report()))
}

pub(super) fn decode_header_storage_in(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
    visitor: &mut dyn StorageVisitor,
    compatibility_defaults: bool,
) -> Result<HeaderStorageSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut bucket_hash_function = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut bucket_hash_function, canonical_u32(field.varint()?)?)?,
            2 => {
                let raw = field.bytes()?;
                let reference = if compatibility_defaults {
                    decode_reference_compatibility(raw, budget, child_depth)?
                } else {
                    decode_reference(raw, budget, child_depth)?
                };
                visitor.visit_header_bucket(ReferenceRecord { raw, reference })?;
            },
            _ => {},
        }
    }
    let snapshot = HeaderStorageSnapshot {
        bucket_hash_function: match bucket_hash_function {
            Some(value) => value,
            None if compatibility_defaults => 0,
            None => return Err(DecodeError::invalid()),
        },
    };
    budget.message(source, depth)?;
    let view: projection::HeaderStorageArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.bucket_hash_function != snapshot.bucket_hash_function {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_header_storage_bucket(
    source: &[u8],
    options: DecodeOptions,
) -> Result<HeaderStorageBucketSnapshot, DecodeError> {
    Ok(decode_header_storage_bucket_with_report(source, options)?.0)
}

pub fn decode_header_storage_bucket_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(HeaderStorageBucketSnapshot, DecodeReport), DecodeError> {
    decode_header_storage_bucket_with_visitor(source, options, &mut ())
}

pub fn decode_header_storage_bucket_with_visitor(
    source: &[u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(HeaderStorageBucketSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_header_storage_bucket_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

fn decode_header_storage_bucket_in(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
    visitor: &mut dyn StorageVisitor,
) -> Result<HeaderStorageBucketSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut bucket_hash_function = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut bucket_hash_function, canonical_u32(field.varint()?)?)?,
            2 => {
                let raw = field.bytes()?;
                let snapshot = decode_header_in(raw, budget, child_depth)?;
                visitor.visit_header_record(HeaderRecord { raw, snapshot })?;
            },
            _ => {},
        }
    }
    let snapshot = HeaderStorageBucketSnapshot {
        bucket_hash_function: bucket_hash_function.ok_or_else(DecodeError::invalid)?,
    };
    budget.message(source, depth)?;
    let view: projection::HeaderStorageBucketArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.bucket_hash_function != snapshot.bucket_hash_function {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_header(source: &[u8], options: DecodeOptions) -> Result<HeaderSnapshot, DecodeError> {
    Ok(decode_header_with_report(source, options)?.0)
}

pub fn decode_header_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(HeaderSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_header_in(source, &mut budget, 1)?;
    Ok((snapshot, budget.report()))
}

fn decode_header_in(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<HeaderSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut index = None;
    let mut size_bits = None;
    let mut hiding_state = None;
    let mut number_of_cells = None;
    let mut cell_style = None;
    let mut text_style = None;
    let mut raw_cell_style = None;
    let mut raw_text_style = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut index, canonical_u32(field.varint()?)?)?,
            2 => set_once(&mut size_bits, field.fixed32()?)?,
            3 => set_once(&mut hiding_state, canonical_u32(field.varint()?)?)?,
            4 => set_once(&mut number_of_cells, canonical_u32(field.varint()?)?)?,
            5 => {
                let raw = field.bytes()?;
                set_once(&mut cell_style, decode_reference(raw, budget, child_depth)?)?;
                raw_cell_style = Some(raw);
            },
            6 => {
                let raw = field.bytes()?;
                set_once(&mut text_style, decode_reference(raw, budget, child_depth)?)?;
                raw_text_style = Some(raw);
            },
            _ => {},
        }
    }
    let snapshot = HeaderSnapshot {
        index: index.ok_or_else(DecodeError::invalid)?,
        size_bits: size_bits.ok_or_else(DecodeError::invalid)?,
        hiding_state: hiding_state.ok_or_else(DecodeError::invalid)?,
        number_of_cells: number_of_cells.ok_or_else(DecodeError::invalid)?,
        cell_style,
        text_style,
    };
    budget.message(source, depth)?;
    let view: projection::HeaderArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.index != snapshot.index
        || view.size_bits != snapshot.size_bits
        || view.hiding_state != snapshot.hiding_state
        || view.number_of_cells != snapshot.number_of_cells
        || view.cell_style != raw_cell_style
        || view.text_style != raw_text_style
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}
