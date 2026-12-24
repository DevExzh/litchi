use super::{
    CellRecordSnapshot, CellRecordTileSnapshot, DecodeError, DecodeOptions, DecodeReport,
    DependencyVisitor, ExpandedEdgeComponent, ExpandedEdgeKind, ExpandedEdgesSnapshot,
    FromToRangeSnapshot, RangeBackDependencySnapshot, RangePrecedentsTileSnapshot,
    decode_cell_coordinate_in, decode_cell_rect_in, decode_internal_range_reference_in,
    decode_range_reference_in, set_once, wire,
};
use litchi_iwa_protos::buffa_numbers_table_cell_dependency_generated::LitchiIwaTableCellDependencyProjection as projection;

pub fn decode_cell_record(
    source: &[u8],
    options: DecodeOptions,
) -> Result<CellRecordSnapshot<'_>, DecodeError> {
    Ok(decode_cell_record_with_report(source, options)?.0)
}

pub fn decode_cell_record_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(CellRecordSnapshot<'_>, DecodeReport), DecodeError> {
    decode_cell_record_with_visitor(source, options, &mut ())
}

pub fn decode_cell_record_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn DependencyVisitor,
) -> Result<(CellRecordSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_cell_record_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

pub(super) fn decode_cell_record_in<'source>(
    source: &'source [u8],
    budget: &mut wire::Budget,
    depth: u32,
    visitor: &mut dyn DependencyVisitor,
) -> Result<CellRecordSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut column = None;
    let mut row = None;
    let mut dirty = None;
    let mut cycle = None;
    let mut calculated = None;
    let mut expanded_edges = None;
    let mut expanded_edges_snapshot = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut column, wire::canonical_u32(field.varint()?)?)?,
            2 => set_once(&mut row, wire::canonical_u32(field.varint()?)?)?,
            3 => set_once(&mut dirty, field.varint()?)?,
            4 => set_once(&mut cycle, wire::canonical_bool(field.varint()?)?)?,
            5 => set_once(&mut calculated, wire::canonical_bool(field.varint()?)?)?,
            6 => {
                let raw = field.bytes()?;
                if expanded_edges.is_some() {
                    return Err(DecodeError::invalid());
                }
                expanded_edges_snapshot =
                    Some(decode_expanded_edges_in(raw, budget, child_depth, visitor)?);
                expanded_edges = Some(raw);
            },
            _ => {},
        }
    }
    let snapshot = CellRecordSnapshot {
        column: column.ok_or_else(DecodeError::invalid)?,
        row: row.ok_or_else(DecodeError::invalid)?,
        dirty_self_plus_precedents_count: dirty,
        is_in_a_cycle: cycle,
        has_calculated_precedents: calculated,
        expanded_edges,
        expanded_edges_snapshot,
    };
    budget.message(source, depth)?;
    let view: projection::CellRecordArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.column != snapshot.column
        || view.row != snapshot.row
        || view.dirty_self_plus_precedents_count != snapshot.dirty_self_plus_precedents_count
        || view.is_in_a_cycle != snapshot.is_in_a_cycle
        || view.has_calculated_precedents != snapshot.has_calculated_precedents
        || view.expanded_edges != snapshot.expanded_edges
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_cell_record_tile(
    source: &[u8],
    options: DecodeOptions,
) -> Result<CellRecordTileSnapshot, DecodeError> {
    Ok(decode_cell_record_tile_with_report(source, options)?.0)
}

pub fn decode_cell_record_tile_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(CellRecordTileSnapshot, DecodeReport), DecodeError> {
    decode_cell_record_tile_with_visitor(source, options, &mut ())
}

pub fn decode_cell_record_tile_with_visitor(
    source: &[u8],
    options: DecodeOptions,
    visitor: &mut dyn DependencyVisitor,
) -> Result<(CellRecordTileSnapshot, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_cell_record_tile_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

fn decode_cell_record_tile_in(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
    visitor: &mut dyn DependencyVisitor,
) -> Result<CellRecordTileSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut internal_owner_id = None;
    let mut tile_column_begin = None;
    let mut tile_row_begin = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(
                &mut internal_owner_id,
                wire::canonical_u32(field.varint()?)?,
            )?,
            2 => set_once(
                &mut tile_column_begin,
                wire::canonical_u32(field.varint()?)?,
            )?,
            3 => set_once(&mut tile_row_begin, wire::canonical_u32(field.varint()?)?)?,
            4 => {
                let record = decode_cell_record_in(field.bytes()?, budget, child_depth, visitor)?;
                visitor.visit_cell_record(record)?;
            },
            _ => {},
        }
    }
    let snapshot = CellRecordTileSnapshot {
        internal_owner_id: internal_owner_id.ok_or_else(DecodeError::invalid)?,
        tile_column_begin: tile_column_begin.ok_or_else(DecodeError::invalid)?,
        tile_row_begin: tile_row_begin.ok_or_else(DecodeError::invalid)?,
    };
    budget.message(source, depth)?;
    let view: projection::CellRecordTileArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.internal_owner_id != snapshot.internal_owner_id
        || view.tile_column_begin != snapshot.tile_column_begin
        || view.tile_row_begin != snapshot.tile_row_begin
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_range_back_dependency(
    source: &[u8],
    options: DecodeOptions,
) -> Result<RangeBackDependencySnapshot<'_>, DecodeError> {
    Ok(decode_range_back_dependency_with_report(source, options)?.0)
}

pub fn decode_range_back_dependency_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(RangeBackDependencySnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_range_back_dependency_in(source, &mut budget, 1)?;
    Ok((snapshot, budget.report()))
}

pub(super) fn decode_range_back_dependency_in<'source>(
    source: &'source [u8],
    budget: &mut wire::Budget,
    depth: u32,
) -> Result<RangeBackDependencySnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut row = None;
    let mut column = None;
    let mut range_reference = None;
    let mut internal_range_reference = None;
    let mut decoded_range_reference = None;
    let mut decoded_internal_range_reference = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut row, wire::canonical_u32(field.varint()?)?)?,
            2 => set_once(&mut column, wire::canonical_u32(field.varint()?)?)?,
            3 => {
                let raw = field.bytes()?;
                if range_reference.is_some() {
                    return Err(DecodeError::invalid());
                }
                decoded_range_reference =
                    Some(decode_range_reference_in(raw, budget, child_depth)?);
                range_reference = Some(raw);
            },
            4 => {
                let raw = field.bytes()?;
                if internal_range_reference.is_some() {
                    return Err(DecodeError::invalid());
                }
                decoded_internal_range_reference = Some(decode_internal_range_reference_in(
                    raw,
                    budget,
                    child_depth,
                )?);
                internal_range_reference = Some(raw);
            },
            _ => {},
        }
    }
    let snapshot = RangeBackDependencySnapshot {
        cell_coord_row: row.ok_or_else(DecodeError::invalid)?,
        cell_coord_column: column.ok_or_else(DecodeError::invalid)?,
        range_reference,
        internal_range_reference,
        decoded_range_reference,
        decoded_internal_range_reference,
    };
    budget.message(source, depth)?;
    let view: projection::RangeBackDependencyArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.cell_coord_row != snapshot.cell_coord_row
        || view.cell_coord_column != snapshot.cell_coord_column
        || view.range_reference != snapshot.range_reference
        || view.internal_range_reference != snapshot.internal_range_reference
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_range_precedents_tile(
    source: &[u8],
    options: DecodeOptions,
) -> Result<RangePrecedentsTileSnapshot, DecodeError> {
    Ok(decode_range_precedents_tile_with_report(source, options)?.0)
}

pub fn decode_range_precedents_tile_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(RangePrecedentsTileSnapshot, DecodeReport), DecodeError> {
    decode_range_precedents_tile_with_visitor(source, options, &mut ())
}

pub fn decode_range_precedents_tile_with_visitor(
    source: &[u8],
    options: DecodeOptions,
    visitor: &mut dyn DependencyVisitor,
) -> Result<(RangePrecedentsTileSnapshot, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_range_precedents_tile_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

fn decode_range_precedents_tile_in(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
    visitor: &mut dyn DependencyVisitor,
) -> Result<RangePrecedentsTileSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut to_owner_id = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut to_owner_id, wire::canonical_u32(field.varint()?)?)?,
            2 => visitor.visit_from_to_range(decode_from_to_range_in(
                field.bytes()?,
                budget,
                child_depth,
            )?)?,
            _ => {},
        }
    }
    let snapshot = RangePrecedentsTileSnapshot {
        to_owner_id: to_owner_id.ok_or_else(DecodeError::invalid)?,
    };
    budget.message(source, depth)?;
    let view: projection::RangePrecedentsTileArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.to_owner_id != snapshot.to_owner_id {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_from_to_range(
    source: &[u8],
    options: DecodeOptions,
) -> Result<FromToRangeSnapshot<'_>, DecodeError> {
    Ok(decode_from_to_range_with_report(source, options)?.0)
}

pub fn decode_from_to_range_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(FromToRangeSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_from_to_range_in(source, &mut budget, 1)?;
    Ok((snapshot, budget.report()))
}

fn decode_from_to_range_in<'source>(
    source: &'source [u8],
    budget: &mut wire::Budget,
    depth: u32,
) -> Result<FromToRangeSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut from_coord = None;
    let mut refers_to_rect = None;
    let mut decoded_from_coord = None;
    let mut decoded_refers_to_rect = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => {
                let raw = field.bytes()?;
                if from_coord.is_some() {
                    return Err(DecodeError::invalid());
                }
                decoded_from_coord = Some(decode_cell_coordinate_in(raw, budget, child_depth)?);
                from_coord = Some(raw);
            },
            2 => {
                let raw = field.bytes()?;
                if refers_to_rect.is_some() {
                    return Err(DecodeError::invalid());
                }
                decoded_refers_to_rect = Some(decode_cell_rect_in(raw, budget, child_depth)?);
                refers_to_rect = Some(raw);
            },
            _ => {},
        }
    }
    let snapshot = FromToRangeSnapshot {
        from_coord: from_coord.ok_or_else(DecodeError::invalid)?,
        refers_to_rect: refers_to_rect.ok_or_else(DecodeError::invalid)?,
        decoded_from_coord: decoded_from_coord.ok_or_else(DecodeError::invalid)?,
        decoded_refers_to_rect: decoded_refers_to_rect.ok_or_else(DecodeError::invalid)?,
    };
    budget.message(source, depth)?;
    let view: projection::FromToRangeArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.from_coord != snapshot.from_coord || view.refers_to_rect != snapshot.refers_to_rect {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_expanded_edges(
    source: &[u8],
    options: DecodeOptions,
) -> Result<ExpandedEdgesSnapshot, DecodeError> {
    Ok(decode_expanded_edges_with_report(source, options)?.0)
}

pub fn decode_expanded_edges_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(ExpandedEdgesSnapshot, DecodeReport), DecodeError> {
    decode_expanded_edges_with_visitor(source, options, &mut ())
}

pub fn decode_expanded_edges_with_visitor(
    source: &[u8],
    options: DecodeOptions,
    visitor: &mut dyn DependencyVisitor,
) -> Result<(ExpandedEdgesSnapshot, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_expanded_edges_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

fn decode_expanded_edges_in(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
    visitor: &mut dyn DependencyVisitor,
) -> Result<ExpandedEdgesSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let mut counts = [0usize; 5];
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        if !(1..=5).contains(&field.number) {
            continue;
        }
        let index = usize::try_from(field.number - 1).map_err(|_error| DecodeError::invalid())?;
        let kind = match field.number {
            1 => ExpandedEdgeKind::LocalRow,
            2 => ExpandedEdgeKind::LocalColumn,
            3 => ExpandedEdgeKind::ExternalRow,
            4 => ExpandedEdgeKind::ExternalColumn,
            5 => ExpandedEdgeKind::InternalOwner,
            _ => return Err(DecodeError::invalid()),
        };
        if let Ok(value) = field.varint() {
            visit_edge_component(kind, value, &mut counts[index], visitor)?;
        } else {
            let mut packed = field.bytes()?;
            while !packed.is_empty() {
                let value = wire::take_canonical_varint(&mut packed)?;
                visit_edge_component(kind, value, &mut counts[index], visitor)?;
            }
        }
    }
    if counts[0] != counts[1] || counts[2] != counts[3] || counts[2] != counts[4] {
        return Err(DecodeError::invalid());
    }
    let snapshot = ExpandedEdgesSnapshot {
        local: counts[0],
        external: counts[2],
    };
    budget.message(source, depth)?;
    let _view: projection::ExpandedEdgesArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    Ok(snapshot)
}

fn visit_edge_component(
    kind: ExpandedEdgeKind,
    value: u64,
    count: &mut usize,
    visitor: &mut dyn DependencyVisitor,
) -> Result<(), DecodeError> {
    let index = *count;
    *count = count.checked_add(1).ok_or_else(DecodeError::invalid)?;
    visitor.visit_expanded_edge_component(ExpandedEdgeComponent {
        kind,
        index,
        value: wire::canonical_u32(value)?,
    })
}
