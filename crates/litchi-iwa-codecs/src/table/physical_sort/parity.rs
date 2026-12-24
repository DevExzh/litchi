use super::{
    BucketSnapshot, Budget, DecodeError, HeaderSnapshot, TileRowInfoSnapshot, TileSnapshot,
};
use litchi_iwa_protos::buffa_table_physical_sort_generated::LitchiIwaTablePhysicalSortProjection as projection;

pub(super) fn parity_tile(
    source: &[u8],
    snapshot: TileSnapshot,
    budget: &mut Budget,
    _depth: u32,
) -> Result<(), DecodeError> {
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
    Ok(())
}

pub(super) fn parity_tile_row(
    source: &[u8],
    snapshot: TileRowInfoSnapshot<'_>,
    budget: &mut Budget,
    _depth: u32,
) -> Result<(), DecodeError> {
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
    Ok(())
}

pub(super) fn parity_header_bucket(
    source: &[u8],
    snapshot: BucketSnapshot,
    budget: &mut Budget,
    _depth: u32,
) -> Result<(), DecodeError> {
    let view: projection::HeaderStorageBucketArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.bucket_hash_function != snapshot.bucket_hash_function {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn parity_header(
    source: &[u8],
    snapshot: HeaderSnapshot,
    budget: &mut Budget,
    _depth: u32,
) -> Result<(), DecodeError> {
    let view: projection::HeaderArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.index != snapshot.index
        || view.size_bits != snapshot.size_bits
        || view.hiding_state != snapshot.hiding_state
        || view.number_of_cells != snapshot.number_of_cells
        || view.cell_style.is_some() != snapshot.has_cell_style
        || view.text_style.is_some() != snapshot.has_text_style
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn parity_uid_map(
    source: &[u8],
    budget: &mut Budget,
    _depth: u32,
) -> Result<(), DecodeError> {
    let _view: projection::ColumnRowUidMapArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    Ok(())
}
