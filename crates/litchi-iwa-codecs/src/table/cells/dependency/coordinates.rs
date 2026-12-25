use super::{
    CellCoordinateSnapshot, CellRectSnapshot, CfuuidSnapshot, ColumnRowSizeSnapshot, DecodeError,
    DecodeOptions, DecodeReport, InternalRangeReferenceSnapshot, RangeCoordinateSnapshot,
    RangeReferenceSnapshot, UuidSnapshot, set_once, wire,
};
use litchi_iwa_protos::buffa_numbers_table_cell_dependency_generated::LitchiIwaTableCellDependencyProjection as projection;

pub fn decode_cell_coordinate(
    source: &[u8],
    options: DecodeOptions,
) -> Result<CellCoordinateSnapshot, DecodeError> {
    Ok(decode_cell_coordinate_with_report(source, options)?.0)
}

pub fn decode_cell_coordinate_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(CellCoordinateSnapshot, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_cell_coordinate_in(source, &mut budget, 1)?;
    Ok((snapshot, budget.report()))
}

pub(super) fn decode_cell_coordinate_in(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
) -> Result<CellCoordinateSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let mut packed_data = None;
    let mut column = None;
    let mut row = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut packed_data, field.fixed32()?)?,
            2 => set_once(&mut column, wire::canonical_u32(field.varint()?)?)?,
            3 => set_once(&mut row, wire::canonical_u32(field.varint()?)?)?,
            _ => {},
        }
    }
    let snapshot = CellCoordinateSnapshot {
        packed_data,
        column,
        row,
    };
    budget.message(source, depth)?;
    let view: projection::CellCoordinateArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.packed_data != snapshot.packed_data
        || view.column != snapshot.column
        || view.row != snapshot.row
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

fn decode_column_row_size_in(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
) -> Result<ColumnRowSizeSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let mut num_columns = None;
    let mut num_rows = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut num_columns, wire::canonical_u32(field.varint()?)?)?,
            2 => set_once(&mut num_rows, wire::canonical_u32(field.varint()?)?)?,
            _ => {},
        }
    }
    let snapshot = ColumnRowSizeSnapshot {
        num_columns,
        num_rows,
    };
    budget.message(source, depth)?;
    let view: projection::ColumnRowSizeLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.num_columns != snapshot.num_columns || view.num_rows != snapshot.num_rows {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub(super) fn decode_cell_rect_in(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
) -> Result<CellRectSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut origin_raw = None;
    let mut size_raw = None;
    let mut origin = None;
    let mut size = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => {
                let raw = field.bytes()?;
                set_once(
                    &mut origin,
                    decode_cell_coordinate_in(raw, budget, child_depth)?,
                )?;
                set_once(&mut origin_raw, raw)?;
            },
            2 => {
                let raw = field.bytes()?;
                set_once(
                    &mut size,
                    decode_column_row_size_in(raw, budget, child_depth)?,
                )?;
                set_once(&mut size_raw, raw)?;
            },
            _ => {},
        }
    }
    let snapshot = CellRectSnapshot {
        origin: origin.ok_or_else(DecodeError::invalid)?,
        size: size.ok_or_else(DecodeError::invalid)?,
    };
    budget.message(source, depth)?;
    let view: projection::CellRectArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.origin != origin_raw.ok_or_else(DecodeError::invalid)?
        || view.size != size_raw.ok_or_else(DecodeError::invalid)?
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub(super) fn decode_cfuuid_in<'source>(
    source: &'source [u8],
    budget: &mut wire::Budget,
    depth: u32,
) -> Result<CfuuidSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let mut uuid_bytes = None;
    let mut words = [None; 4];
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut uuid_bytes, field.bytes()?)?,
            2..=5 => {
                let index =
                    usize::try_from(field.number - 2).map_err(|_error| DecodeError::invalid())?;
                set_once(&mut words[index], wire::canonical_u32(field.varint()?)?)?;
            },
            _ => {},
        }
    }
    if uuid_bytes.is_some() && words.iter().any(Option::is_some) {
        return Err(DecodeError::invalid());
    }
    let snapshot = CfuuidSnapshot { uuid_bytes, words };
    budget.message(source, depth)?;
    let view: projection::CFUUIDArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.uuid_bytes != snapshot.uuid_bytes
        || view.uuid_w0 != snapshot.words[0]
        || view.uuid_w1 != snapshot.words[1]
        || view.uuid_w2 != snapshot.words[2]
        || view.uuid_w3 != snapshot.words[3]
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_range_reference(
    source: &[u8],
    options: DecodeOptions,
) -> Result<RangeReferenceSnapshot<'_>, DecodeError> {
    Ok(decode_range_reference_with_report(source, options)?.0)
}

pub fn decode_range_reference_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(RangeReferenceSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_range_reference_in(source, &mut budget, 1)?;
    Ok((snapshot, budget.report()))
}

pub(super) fn decode_range_reference_in<'source>(
    source: &'source [u8],
    budget: &mut wire::Budget,
    depth: u32,
) -> Result<RangeReferenceSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut table_id_raw = None;
    let mut table_id = None;
    let mut values = [None; 4];
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => {
                let raw = field.bytes()?;
                set_once(&mut table_id, decode_cfuuid_in(raw, budget, child_depth)?)?;
                set_once(&mut table_id_raw, raw)?;
            },
            2..=5 => {
                let index =
                    usize::try_from(field.number - 2).map_err(|_error| DecodeError::invalid())?;
                set_once(&mut values[index], wire::canonical_u32(field.varint()?)?)?;
            },
            _ => {},
        }
    }
    let range = RangeCoordinateSnapshot {
        top_left_column: values[0].ok_or_else(DecodeError::invalid)?,
        top_left_row: values[1].ok_or_else(DecodeError::invalid)?,
        bottom_right_column: values[2].ok_or_else(DecodeError::invalid)?,
        bottom_right_row: values[3].ok_or_else(DecodeError::invalid)?,
    };
    let snapshot = RangeReferenceSnapshot {
        table_id: table_id.ok_or_else(DecodeError::invalid)?,
        range,
    };
    budget.message(source, depth)?;
    let view: projection::RangeReferenceArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.table_id != table_id_raw.ok_or_else(DecodeError::invalid)?
        || view.top_left_column != range.top_left_column
        || view.top_left_row != range.top_left_row
        || view.bottom_right_column != range.bottom_right_column
        || view.bottom_right_row != range.bottom_right_row
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub(super) fn decode_range_coordinate_in(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
) -> Result<RangeCoordinateSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let mut values = [None; 4];
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        if (1..=4).contains(&field.number) {
            let index =
                usize::try_from(field.number - 1).map_err(|_error| DecodeError::invalid())?;
            set_once(&mut values[index], wire::canonical_u32(field.varint()?)?)?;
        }
    }
    let snapshot = RangeCoordinateSnapshot {
        top_left_column: values[0].ok_or_else(DecodeError::invalid)?,
        top_left_row: values[1].ok_or_else(DecodeError::invalid)?,
        bottom_right_column: values[2].ok_or_else(DecodeError::invalid)?,
        bottom_right_row: values[3].ok_or_else(DecodeError::invalid)?,
    };
    budget.message(source, depth)?;
    let view: projection::RangeCoordinateArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.top_left_column != snapshot.top_left_column
        || view.top_left_row != snapshot.top_left_row
        || view.bottom_right_column != snapshot.bottom_right_column
        || view.bottom_right_row != snapshot.bottom_right_row
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_internal_range_reference(
    source: &[u8],
    options: DecodeOptions,
) -> Result<InternalRangeReferenceSnapshot, DecodeError> {
    Ok(decode_internal_range_reference_with_report(source, options)?.0)
}

pub fn decode_internal_range_reference_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(InternalRangeReferenceSnapshot, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_internal_range_reference_in(source, &mut budget, 1)?;
    Ok((snapshot, budget.report()))
}

pub(super) fn decode_internal_range_reference_in(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
) -> Result<InternalRangeReferenceSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut owner_id = None;
    let mut range_raw = None;
    let mut range = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut owner_id, wire::canonical_u32(field.varint()?)?)?,
            2 => {
                let raw = field.bytes()?;
                set_once(
                    &mut range,
                    decode_range_coordinate_in(raw, budget, child_depth)?,
                )?;
                set_once(&mut range_raw, raw)?;
            },
            _ => {},
        }
    }
    let snapshot = InternalRangeReferenceSnapshot {
        owner_id: owner_id.ok_or_else(DecodeError::invalid)?,
        range: range.ok_or_else(DecodeError::invalid)?,
    };
    budget.message(source, depth)?;
    let view: projection::InternalRangeReferenceArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.owner_id != snapshot.owner_id
        || view.range != range_raw.ok_or_else(DecodeError::invalid)?
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub(super) fn decode_uuid(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
) -> Result<UuidSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let mut lower = None;
    let mut upper = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut lower, field.varint()?)?,
            2 => set_once(&mut upper, field.varint()?)?,
            _ => {},
        }
    }
    Ok(UuidSnapshot {
        lower: lower.ok_or_else(DecodeError::invalid)?,
        upper: upper.ok_or_else(DecodeError::invalid)?,
    })
}
