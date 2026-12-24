use super::{
    CalculationEngineSnapshot, DecodeError, DecodeOptions, DecodeReport, DependencyTrackerSnapshot,
    DependencyVisitor, FormulaOwnerDependenciesSnapshot, ReferenceRecord, decode_cell_record_in,
    decode_range_back_dependency_in, decode_uuid, inbound, set_once, unique_raw, wire,
};
use litchi_iwa_protos::buffa_numbers_table_cell_dependency_generated::LitchiIwaTableCellDependencyProjection as projection;

pub fn decode_calculation_engine(
    source: &[u8],
    options: DecodeOptions,
) -> Result<CalculationEngineSnapshot<'_>, DecodeError> {
    Ok(decode_calculation_engine_with_report(source, options)?.0)
}

pub fn decode_calculation_engine_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(CalculationEngineSnapshot<'_>, DecodeReport), DecodeError> {
    decode_calculation_engine_with_visitor(source, options, &mut ())
}

pub fn decode_calculation_engine_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn DependencyVisitor,
) -> Result<(CalculationEngineSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_calculation_engine_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

fn decode_calculation_engine_in<'source>(
    source: &'source [u8],
    budget: &mut wire::Budget,
    depth: u32,
    visitor: &mut dyn DependencyVisitor,
) -> Result<CalculationEngineSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut base_date_1904 = None;
    let mut dependency_tracker = None;
    let mut named_reference_manager = None;
    let mut remote_data_store = None;
    let mut header_name_manager = None;
    let mut refs_to_dirty = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut base_date_1904, wire::canonical_bool(field.varint()?)?)?,
            2 => {
                let raw = field.bytes()?;
                if dependency_tracker.is_some() {
                    return Err(DecodeError::invalid());
                }
                let _ = decode_dependency_tracker_in(raw, budget, child_depth, visitor)?;
                dependency_tracker = Some(raw);
            },
            3 => {
                let raw = field.bytes()?;
                let reference = wire::decode_reference(raw, budget, child_depth)?;
                set_once(&mut named_reference_manager, (raw, reference))?;
            },
            12 => {
                let raw = field.bytes()?;
                let reference = wire::decode_reference(raw, budget, child_depth)?;
                set_once(&mut remote_data_store, (raw, reference))?;
            },
            14 => {
                let raw = field.bytes()?;
                let reference = wire::decode_reference(raw, budget, child_depth)?;
                set_once(&mut header_name_manager, (raw, reference))?;
            },
            15 => {
                let raw = field.bytes()?;
                let reference = wire::decode_reference(raw, budget, child_depth)?;
                set_once(&mut refs_to_dirty, (raw, reference))?;
            },
            _ => {},
        }
    }
    let snapshot = CalculationEngineSnapshot {
        base_date_1904,
        dependency_tracker: dependency_tracker.ok_or_else(DecodeError::invalid)?,
        named_reference_manager: named_reference_manager.map(|(_raw, reference)| reference),
        remote_data_store: remote_data_store.map(|(_raw, reference)| reference),
        header_name_manager: header_name_manager.map(|(_raw, reference)| reference),
        refs_to_dirty: refs_to_dirty.map(|(_raw, reference)| reference),
    };
    budget.message(source, depth)?;
    let view: projection::CalculationEngineArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.base_date_1904 != snapshot.base_date_1904
        || view.dependency_tracker != snapshot.dependency_tracker
        || view.named_reference_manager != named_reference_manager.map(|(raw, _reference)| raw)
        || view.remote_data_store != remote_data_store.map(|(raw, _reference)| raw)
        || view.header_name_manager != header_name_manager.map(|(raw, _reference)| raw)
        || view.refs_to_dirty != refs_to_dirty.map(|(raw, _reference)| raw)
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_dependency_tracker(
    source: &[u8],
    options: DecodeOptions,
) -> Result<DependencyTrackerSnapshot<'_>, DecodeError> {
    Ok(decode_dependency_tracker_with_report(source, options)?.0)
}

pub fn decode_dependency_tracker_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(DependencyTrackerSnapshot<'_>, DecodeReport), DecodeError> {
    decode_dependency_tracker_with_visitor(source, options, &mut ())
}

pub fn decode_dependency_tracker_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn DependencyVisitor,
) -> Result<(DependencyTrackerSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_dependency_tracker_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

fn decode_dependency_tracker_in<'source>(
    source: &'source [u8],
    budget: &mut wire::Budget,
    depth: u32,
    visitor: &mut dyn DependencyVisitor,
) -> Result<DependencyTrackerSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut owner_id_map = None;
    let mut number_of_formulas = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 | 2 | 4 => wire::scan_opaque_message(field.bytes()?, budget, child_depth)?,
            3 => {
                let raw = field.bytes()?;
                if owner_id_map.is_some() {
                    return Err(DecodeError::invalid());
                }
                wire::scan_opaque_message(raw, budget, child_depth)?;
                owner_id_map = Some(raw);
            },
            5 => set_once(&mut number_of_formulas, field.varint()?)?,
            6 => {
                let raw = field.bytes()?;
                let reference = wire::decode_reference(raw, budget, child_depth)?;
                visitor.visit_formula_owner_dependency(ReferenceRecord { raw, reference })?;
            },
            _ => {},
        }
    }
    let snapshot = DependencyTrackerSnapshot {
        owner_id_map,
        number_of_formulas,
    };
    budget.message(source, depth)?;
    let view: projection::DependencyTrackerArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.owner_id_map != snapshot.owner_id_map
        || view.number_of_formulas != snapshot.number_of_formulas
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

pub fn decode_formula_owner_dependencies(
    source: &[u8],
    options: DecodeOptions,
) -> Result<FormulaOwnerDependenciesSnapshot<'_>, DecodeError> {
    Ok(decode_formula_owner_dependencies_with_report(source, options)?.0)
}

pub fn decode_formula_owner_dependencies_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(FormulaOwnerDependenciesSnapshot<'_>, DecodeReport), DecodeError> {
    decode_formula_owner_dependencies_with_visitor(source, options, &mut ())
}

pub fn decode_formula_owner_dependencies_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn DependencyVisitor,
) -> Result<(FormulaOwnerDependenciesSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    let snapshot = decode_formula_owner_dependencies_in(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

/// Decode a formula-owner dependency envelope while streaming typed inbound
/// facts through [`DependencyVisitor`]. This explicit spelling is useful to
/// callers whose only interest is the dependency proof; it is an alias of the
/// regular owner projection and shares its one strict aggregate budget.
pub fn decode_formula_owner_dependency_facts_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn DependencyVisitor,
) -> Result<(FormulaOwnerDependenciesSnapshot<'source>, DecodeReport), DecodeError> {
    decode_formula_owner_dependencies_with_visitor(source, options, visitor)
}

/// Decode a formula-owner dependency envelope and retain only the borrowed
/// owner snapshot. Typed facts are available through the visitor variant.
pub fn decode_formula_owner_dependency_facts(
    source: &[u8],
    options: DecodeOptions,
) -> Result<FormulaOwnerDependenciesSnapshot<'_>, DecodeError> {
    decode_formula_owner_dependencies(source, options)
}

/// Decode a formula-owner dependency envelope and return its aggregate strict
/// accounting. Typed facts are available through the visitor variant.
pub fn decode_formula_owner_dependency_facts_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(FormulaOwnerDependenciesSnapshot<'_>, DecodeReport), DecodeError> {
    decode_formula_owner_dependencies_with_report(source, options)
}

fn decode_formula_owner_dependencies_in<'source>(
    source: &'source [u8],
    budget: &mut wire::Budget,
    depth: u32,
    visitor: &mut dyn DependencyVisitor,
) -> Result<FormulaOwnerDependenciesSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut raw: [Option<&'source [u8]>; 16] = [None; 16];
    let mut formula_owner_uid = None;
    let mut internal_formula_owner_id = None;
    let mut owner_kind = None;
    let mut formula_owner = None;
    let mut base_owner_uid = None;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        let index = usize::try_from(field.number).map_err(|_conversion| DecodeError::invalid())?;
        match field.number {
            1 => {
                let payload = field.bytes()?;
                if raw[0].is_some() {
                    return Err(DecodeError::invalid());
                }
                formula_owner_uid = Some(decode_uuid(payload, budget, child_depth)?);
                raw[0] = Some(payload);
            },
            2 => set_once(
                &mut internal_formula_owner_id,
                wire::canonical_u32(field.varint()?)?,
            )?,
            3 => set_once(&mut owner_kind, wire::canonical_u32(field.varint()?)?)?,
            4 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                decode_cell_dependencies(payload, budget, child_depth, visitor)?;
            },
            5 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                decode_range_dependencies(payload, budget, child_depth, visitor)?;
            },
            6 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                inbound::decode_volatile_dependencies_in(payload, budget, child_depth, visitor)?;
            },
            7 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                inbound::decode_spanning_dependencies_in(
                    payload,
                    budget,
                    child_depth,
                    inbound::SpanningDependencyAxis::Column,
                    visitor,
                )?;
            },
            8 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                inbound::decode_spanning_dependencies_in(
                    payload,
                    budget,
                    child_depth,
                    inbound::SpanningDependencyAxis::Row,
                    visitor,
                )?;
            },
            9 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                inbound::decode_whole_owner_dependencies_in(payload, budget, child_depth, visitor)?;
            },
            10 | 16 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                wire::scan_opaque_message(payload, budget, child_depth)?;
            },
            11 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                formula_owner = Some(wire::decode_reference(payload, budget, child_depth)?);
            },
            12 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                base_owner_uid = Some(decode_uuid(payload, budget, child_depth)?);
            },
            13 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                decode_reference_container(payload, budget, child_depth, visitor, false)?;
            },
            14 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                inbound::decode_uuid_references_in(payload, budget, child_depth, visitor)?;
            },
            15 => {
                let payload = unique_raw(&mut raw[index - 1], field.bytes()?)?;
                decode_reference_container(payload, budget, child_depth, visitor, true)?;
            },
            _ => {},
        }
    }
    let snapshot = FormulaOwnerDependenciesSnapshot {
        formula_owner_uid: formula_owner_uid.ok_or_else(DecodeError::invalid)?,
        internal_formula_owner_id: internal_formula_owner_id.ok_or_else(DecodeError::invalid)?,
        owner_kind,
        cell_dependencies: raw[3],
        range_dependencies: raw[4],
        volatile_dependencies: raw[5],
        spanning_column_dependencies: raw[6],
        spanning_row_dependencies: raw[7],
        whole_owner_dependencies: raw[8],
        cell_errors: raw[9],
        formula_owner,
        base_owner_uid,
        tiled_cell_dependencies: raw[12],
        uuid_references: raw[13],
        tiled_range_dependencies: raw[14],
        spill_range_sizes: raw[15],
    };
    budget.message(source, depth)?;
    let view: projection::FormulaOwnerDependenciesArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.formula_owner_uid != raw[0].ok_or_else(DecodeError::invalid)?
        || view.internal_formula_owner_id != snapshot.internal_formula_owner_id
        || view.owner_kind != snapshot.owner_kind
        || view.cell_dependencies != raw[3]
        || view.range_dependencies != raw[4]
        || view.volatile_dependencies != raw[5]
        || view.spanning_column_dependencies != raw[6]
        || view.spanning_row_dependencies != raw[7]
        || view.whole_owner_dependencies != raw[8]
        || view.cell_errors != raw[9]
        || view.formula_owner != raw[10]
        || view.base_owner_uid != raw[11]
        || view.tiled_cell_dependencies != raw[12]
        || view.uuid_references != raw[13]
        || view.tiled_range_dependencies != raw[14]
        || view.spill_range_sizes != raw[15]
    {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

fn decode_cell_dependencies(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
    visitor: &mut dyn DependencyVisitor,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        if field.number == 1 {
            let record = decode_cell_record_in(field.bytes()?, budget, child_depth, visitor)?;
            visitor.visit_cell_record(record)?;
        }
    }
    Ok(())
}

fn decode_range_dependencies(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
    visitor: &mut dyn DependencyVisitor,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        if field.number == 2 {
            visitor.visit_range_back_dependency(decode_range_back_dependency_in(
                field.bytes()?,
                budget,
                child_depth,
            )?)?;
        }
    }
    Ok(())
}

fn decode_reference_container(
    source: &[u8],
    budget: &mut wire::Budget,
    depth: u32,
    visitor: &mut dyn DependencyVisitor,
    range: bool,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut remaining = source;
    while let Some(field) = wire::next_field(&mut remaining, budget, depth)? {
        if field.number == 1 {
            let raw = field.bytes()?;
            let reference = wire::decode_reference(raw, budget, child_depth)?;
            let record = ReferenceRecord { raw, reference };
            if range {
                visitor.visit_tiled_range_dependency(record)?;
            } else {
                visitor.visit_tiled_cell_dependency(record)?;
            }
        }
    }
    Ok(())
}
