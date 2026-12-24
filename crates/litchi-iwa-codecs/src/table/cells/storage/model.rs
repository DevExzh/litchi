use super::{
    Budget, DataStoreSnapshot, DecodeError, DecodeOptions, DecodeReport, ReferenceSnapshot,
    RichTextPayloadSnapshot, StorageVisitor, TableModelDataStoreSnapshot, TableModelSnapshot,
    canonical_u32, decode_canonical_reference, decode_header_storage_in, decode_reference,
    decode_reference_compatibility, decode_tile_storage_in, default_reference, next_field,
    scan_opaque_message, set_once, strict_utf8,
};
use litchi_iwa_protos::buffa_numbers_table_cell_storage_generated::LitchiIwaTableCellProjection as projection;

/// Decode one table model without retaining collection-width state.
pub fn decode_table_model(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableModelSnapshot<'_>, DecodeError> {
    Ok(decode_table_model_with_report(source, options)?.0)
}

/// Decode one table model and return exact aggregate resource consumption.
pub fn decode_table_model_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableModelSnapshot<'_>, DecodeReport), DecodeError> {
    decode_table_model_with_visitor(source, options, &mut ())
}

/// Decode a historical table-model payload while treating omitted proto2
/// required fields as their generated default values.
///
/// Numbers compatibility fixtures and older archives may omit metadata-only
/// required fields that Buffa materializes as defaults. The selected storage
/// routes remain strict; this mode only relaxes the model/datastore envelope
/// so the archive-free projection can preserve that historical behavior.
pub fn decode_table_model_compatibility_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableModelSnapshot<'_>, DecodeReport), DecodeError> {
    decode_table_model_compatibility_with_visitor(source, options, &mut ())
}

/// Decode a native table-model envelope while projecting only its selected
/// base-data-store routes through the compatibility envelope.
///
/// The model root, dimensions, identity, and selected optional references
/// remain strict. This narrow recovery route exists for native archives whose
/// unselected row/header metadata is malformed: the table can still be
/// opened, while a later operation that needs that metadata remains the
/// authority for rejecting the source.
pub fn decode_table_model_with_compatibility_data_store_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableModelSnapshot<'_>, DecodeReport), DecodeError> {
    let (snapshot, report) = decode_table_model_with_data_store_and_visitor_mode(
        source,
        options,
        &mut (),
        false,
        DataStoreProjection::DenseNative,
    )?;
    Ok((snapshot.model(), report))
}

/// Decode a model and stream every selected repeated storage record.
pub fn decode_table_model_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(TableModelSnapshot<'source>, DecodeReport), DecodeError> {
    let (snapshot, report) = decode_table_model_with_data_store_and_visitor_mode(
        source,
        options,
        visitor,
        false,
        DataStoreProjection::Strict,
    )?;
    Ok((snapshot.model(), report))
}

/// Decode a strict model and return its model and DataStore projections from
/// one traversal while streaming selected repeated storage records.
pub fn decode_table_model_with_data_store_and_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(TableModelDataStoreSnapshot<'source>, DecodeReport), DecodeError> {
    decode_table_model_with_data_store_and_visitor_mode(
        source,
        options,
        visitor,
        false,
        DataStoreProjection::Strict,
    )
}

/// Compatibility variant of [`decode_table_model_with_visitor`].
pub fn decode_table_model_compatibility_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(TableModelSnapshot<'source>, DecodeReport), DecodeError> {
    let (snapshot, report) = decode_table_model_with_data_store_and_visitor_mode(
        source,
        options,
        visitor,
        true,
        DataStoreProjection::Compatibility,
    )?;
    Ok((snapshot.model(), report))
}

/// Compatibility variant of
/// [`decode_table_model_with_data_store_and_visitor`].
pub fn decode_table_model_compatibility_with_data_store_and_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(TableModelDataStoreSnapshot<'source>, DecodeReport), DecodeError> {
    decode_table_model_with_data_store_and_visitor_mode(
        source,
        options,
        visitor,
        true,
        DataStoreProjection::Compatibility,
    )
}

/// Decode a compatibility model while strictly traversing its header and tile
/// storage containers.
///
/// Historical readers intentionally leave those two nested envelopes opaque
/// so sparse compatibility payloads with arbitrary bytes remain admissible.
/// Graph owners that need the physical header/tile references can opt into
/// this route; model defaults and all DataStore reference defaults retain the
/// compatibility projection, while the nested containers are validated and
/// streamed through `visitor` in the same finite budget.
pub fn decode_table_model_compatibility_with_strict_storage_and_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(TableModelDataStoreSnapshot<'source>, DecodeReport), DecodeError> {
    decode_table_model_with_data_store_and_visitor_mode(
        source,
        options,
        visitor,
        true,
        DataStoreProjection::CompatibilityWithStrictStorage,
    )
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum DataStoreProjection {
    Strict,
    Compatibility,
    CompatibilityWithStrictStorage,
    DenseNative,
}

fn decode_style_reference(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
    data_store_projection: DataStoreProjection,
) -> Result<ReferenceSnapshot, DecodeError> {
    if data_store_projection == DataStoreProjection::Compatibility {
        // Historical compatibility model envelopes may encode omitted
        // required style references as an explicit zero-identifier proto2
        // default. Dense-native model roots remain strict; only their nested
        // DataStore metadata routes are projected compatibly.
        decode_reference_compatibility(source, budget, depth)
    } else {
        decode_reference(source, budget, depth)
    }
}

fn decode_table_model_with_data_store_and_visitor_mode<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
    compatibility_defaults: bool,
    data_store_projection: DataStoreProjection,
) -> Result<(TableModelDataStoreSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_table_model_in(
        source,
        &mut budget,
        1,
        visitor,
        compatibility_defaults,
        data_store_projection,
    )?;
    Ok((snapshot, budget.report()))
}

fn decode_table_model_in<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
    visitor: &mut dyn StorageVisitor,
    compatibility_defaults: bool,
    data_store_projection: DataStoreProjection,
) -> Result<TableModelDataStoreSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut table_id = None;
    let mut table_name = None;
    let mut base_data_store = None;
    let mut base_data_store_snapshot = None;
    let mut store_references = 0;
    let mut number_of_rows = None;
    let mut number_of_columns = None;
    let mut table_style = None;
    let mut body_text_style = None;
    let mut header_row_text_style = None;
    let mut header_column_text_style = None;
    let mut footer_row_text_style = None;
    let mut body_cell_style = None;
    let mut header_row_style = None;
    let mut header_column_style = None;
    let mut footer_row_style = None;
    let mut table_name_style = None;
    let mut table_name_shape_style = None;
    let mut hidden_columns = None;
    let mut hidden_rows = None;
    let mut conditional_owner = None;
    let mut pivot_owner = None;
    let mut category_owner = None;
    let mut spill_owner = None;
    let mut base_column_row_uids = None;
    let mut stroke_sidecar = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if compatibility_defaults && !matches!(field.number, 4 | 6 | 7 | 8 | 46 | 49) {
            continue;
        }
        match field.number {
            1 => {
                let raw = field.bytes()?;
                set_once(&mut table_id, strict_utf8(raw, budget)?)?;
            },
            4 => {
                let raw = field.bytes()?;
                if base_data_store.is_some() {
                    return Err(DecodeError::invalid());
                }
                let before = budget.report().references();
                let store =
                    decode_data_store_in(raw, budget, child_depth, visitor, data_store_projection)?;
                store_references = budget.report().references() - before;
                base_data_store = Some(raw);
                base_data_store_snapshot = Some(store);
            },
            3 => {
                let raw = field.bytes()?;
                set_once(
                    &mut table_style,
                    decode_style_reference(raw, budget, child_depth, data_store_projection)?,
                )?;
            },
            18 => {
                let raw = field.bytes()?;
                set_once(
                    &mut body_cell_style,
                    decode_style_reference(raw, budget, child_depth, data_store_projection)?,
                )?;
            },
            19 => {
                let raw = field.bytes()?;
                set_once(
                    &mut header_row_style,
                    decode_style_reference(raw, budget, child_depth, data_store_projection)?,
                )?;
            },
            20 => {
                let raw = field.bytes()?;
                set_once(
                    &mut header_column_style,
                    decode_style_reference(raw, budget, child_depth, data_store_projection)?,
                )?;
            },
            21 => {
                let raw = field.bytes()?;
                set_once(
                    &mut footer_row_style,
                    decode_style_reference(raw, budget, child_depth, data_store_projection)?,
                )?;
            },
            24 => {
                let raw = field.bytes()?;
                set_once(
                    &mut body_text_style,
                    decode_style_reference(raw, budget, child_depth, data_store_projection)?,
                )?;
            },
            25 => {
                let raw = field.bytes()?;
                set_once(
                    &mut header_row_text_style,
                    decode_style_reference(raw, budget, child_depth, data_store_projection)?,
                )?;
            },
            26 => {
                let raw = field.bytes()?;
                set_once(
                    &mut header_column_text_style,
                    decode_style_reference(raw, budget, child_depth, data_store_projection)?,
                )?;
            },
            27 => {
                let raw = field.bytes()?;
                set_once(
                    &mut footer_row_text_style,
                    decode_style_reference(raw, budget, child_depth, data_store_projection)?,
                )?;
            },
            30 => {
                let raw = field.bytes()?;
                set_once(
                    &mut table_name_style,
                    decode_style_reference(raw, budget, child_depth, data_store_projection)?,
                )?;
            },
            36 => {
                let raw = field.bytes()?;
                set_once(
                    &mut table_name_shape_style,
                    decode_style_reference(raw, budget, child_depth, data_store_projection)?,
                )?;
            },
            46 => {
                let raw = field.bytes()?;
                let reference = if compatibility_defaults {
                    decode_reference_compatibility(raw, budget, child_depth)?
                } else {
                    decode_reference(raw, budget, child_depth)?
                };
                set_once(&mut base_column_row_uids, reference)?;
            },
            49 => {
                let raw = field.bytes()?;
                let reference = if compatibility_defaults {
                    decode_reference_compatibility(raw, budget, child_depth)?
                } else {
                    decode_reference(raw, budget, child_depth)?
                };
                set_once(&mut stroke_sidecar, reference)?;
            },
            6 => set_once(&mut number_of_rows, canonical_u32(field.varint()?)?)?,
            7 => set_once(&mut number_of_columns, canonical_u32(field.varint()?)?)?,
            8 if compatibility_defaults => {
                // Historical generated decoding follows protobuf's singular
                // scalar rule for this compatibility-only projection: when a
                // malformed-but-readable archive repeats the display name,
                // the final value wins.  Keep the strict table-model route
                // below unchanged; the names transaction still uses its
                // independent strict projection and rejects the duplicate
                // source before publication.
                table_name = Some(strict_utf8(field.bytes()?, budget)?);
            },
            8 => set_once(&mut table_name, strict_utf8(field.bytes()?, budget)?)?,
            34 => {
                let raw = field.bytes()?;
                let reference = decode_reference(raw, budget, child_depth)?;
                set_once(&mut hidden_columns, (raw, reference))?;
            },
            35 => {
                let raw = field.bytes()?;
                let reference = decode_reference(raw, budget, child_depth)?;
                set_once(&mut hidden_rows, (raw, reference))?;
            },
            39 => {
                let raw = field.bytes()?;
                if conditional_owner.is_some() {
                    return Err(DecodeError::invalid());
                }
                scan_opaque_message(raw, budget, child_depth)?;
                conditional_owner = Some(raw);
            },
            85 => {
                let raw = field.bytes()?;
                let reference = decode_reference(raw, budget, child_depth)?;
                set_once(&mut pivot_owner, (raw, reference))?;
            },
            86 => {
                let raw = field.bytes()?;
                let reference = decode_reference(raw, budget, child_depth)?;
                set_once(&mut category_owner, (raw, reference))?;
            },
            93 => {
                let raw = field.bytes()?;
                if spill_owner.is_some() {
                    return Err(DecodeError::invalid());
                }
                scan_opaque_message(raw, budget, child_depth)?;
                spill_owner = Some(raw);
            },
            _ => {},
        }
    }
    let snapshot = TableModelSnapshot {
        table_id: match table_id {
            Some(value) => value,
            None if compatibility_defaults => "",
            None => return Err(DecodeError::invalid()),
        },
        table_name: match table_name {
            Some(value) => value,
            None if compatibility_defaults => "",
            None => return Err(DecodeError::invalid()),
        },
        base_data_store: match base_data_store {
            Some(value) => value,
            None if compatibility_defaults => &[],
            None => return Err(DecodeError::invalid()),
        },
        number_of_rows: match number_of_rows {
            Some(value) => value,
            None if compatibility_defaults => 0,
            None => return Err(DecodeError::invalid()),
        },
        number_of_columns: match number_of_columns {
            Some(value) => value,
            None if compatibility_defaults => 0,
            None => return Err(DecodeError::invalid()),
        },
        table_style,
        body_text_style,
        header_row_text_style,
        header_column_text_style,
        footer_row_text_style,
        body_cell_style,
        header_row_style,
        header_column_style,
        footer_row_style,
        table_name_style,
        table_name_shape_style,
        hidden_state_formula_owner_for_columns: hidden_columns.map(|(_raw, reference)| reference),
        hidden_state_formula_owner_for_rows: hidden_rows.map(|(_raw, reference)| reference),
        conditional_style_formula_owner_id: conditional_owner,
        pivot_owner: pivot_owner.map(|(_raw, reference)| reference),
        category_owner: category_owner.map(|(_raw, reference)| reference),
        spill_owner,
        base_column_row_uids,
        stroke_sidecar,
    };
    if !compatibility_defaults {
        budget.message(source, depth)?;
        let view: projection::TableModelArchiveLazyView<'_> = budget
            .options
            .buffa()
            .decode_lazy_view(source)
            .map_err(|_error| DecodeError::invalid())?;
        if view.table_id != snapshot.table_id
            || view.base_data_store != snapshot.base_data_store
            || view.number_of_rows != snapshot.number_of_rows
            || view.number_of_columns != snapshot.number_of_columns
            || view.table_name != snapshot.table_name
            || view.hidden_state_formula_owner_for_columns
                != hidden_columns.map(|(raw, _reference)| raw)
            || view.hidden_state_formula_owner_for_rows != hidden_rows.map(|(raw, _reference)| raw)
            || view.conditional_style_formula_owner_id
                != snapshot.conditional_style_formula_owner_id
            || view.pivot_owner != pivot_owner.map(|(raw, _reference)| raw)
            || view.category_owner != category_owner.map(|(raw, _reference)| raw)
            || view.spill_owner != snapshot.spill_owner
        {
            return Err(DecodeError::invalid());
        }
    }
    Ok(TableModelDataStoreSnapshot {
        store_references,
        model: snapshot,
        data_store: base_data_store_snapshot.ok_or_else(DecodeError::invalid)?,
    })
}

/// Decode one native data-store envelope.
pub fn decode_data_store(
    source: &[u8],
    options: DecodeOptions,
) -> Result<DataStoreSnapshot<'_>, DecodeError> {
    Ok(decode_data_store_with_report(source, options)?.0)
}

pub fn decode_data_store_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(DataStoreSnapshot<'_>, DecodeReport), DecodeError> {
    decode_data_store_with_visitor(source, options, &mut ())
}

/// Decode a historical base-data-store envelope with generated proto2
/// defaults for omitted metadata-only required fields. Nested tile/header
/// records and non-empty references remain strictly validated.
pub fn decode_data_store_compatibility_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(DataStoreSnapshot<'_>, DecodeReport), DecodeError> {
    decode_data_store_compatibility_with_visitor(source, options, &mut ())
}

/// Decode a native base-data-store envelope while deferring only the
/// metadata-only row/header routes. Selected sidecar references and tile
/// storage remain on the strict route; this mode is used only after a native
/// model's strict envelope has identified an unselected metadata failure.
pub fn decode_data_store_dense_native_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(DataStoreSnapshot<'_>, DecodeReport), DecodeError> {
    decode_data_store_with_visitor_mode(source, options, &mut (), DataStoreProjection::DenseNative)
}

pub fn decode_data_store_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(DataStoreSnapshot<'source>, DecodeReport), DecodeError> {
    decode_data_store_with_visitor_mode(source, options, visitor, DataStoreProjection::Strict)
}

/// Compatibility variant of [`decode_data_store_with_visitor`].
pub fn decode_data_store_compatibility_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(DataStoreSnapshot<'source>, DecodeReport), DecodeError> {
    decode_data_store_with_visitor_mode(
        source,
        options,
        visitor,
        DataStoreProjection::Compatibility,
    )
}

/// Decode a compatibility DataStore while strictly traversing its nested
/// header and tile storage containers. This is the standalone counterpart to
/// [`decode_table_model_compatibility_with_strict_storage_and_visitor`].
pub fn decode_data_store_compatibility_with_strict_storage_and_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
) -> Result<(DataStoreSnapshot<'source>, DecodeReport), DecodeError> {
    decode_data_store_with_visitor_mode(
        source,
        options,
        visitor,
        DataStoreProjection::CompatibilityWithStrictStorage,
    )
}

fn decode_data_store_with_visitor_mode<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn StorageVisitor,
    data_store_projection: DataStoreProjection,
) -> Result<(DataStoreSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_data_store_in(source, &mut budget, 1, visitor, data_store_projection)?;
    Ok((snapshot, budget.report()))
}

fn decode_data_store_in<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
    visitor: &mut dyn StorageVisitor,
    data_store_projection: DataStoreProjection,
) -> Result<DataStoreSnapshot<'source>, DecodeError> {
    let compatibility_defaults = matches!(
        data_store_projection,
        DataStoreProjection::Compatibility | DataStoreProjection::CompatibilityWithStrictStorage
    );
    let strict_compatibility_storage =
        data_store_projection == DataStoreProjection::CompatibilityWithStrictStorage;
    let dense_native = data_store_projection == DataStoreProjection::DenseNative;
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut raw_fields: [Option<&'source [u8]>; 22] = [None; 22];
    let mut refs: [Option<ReferenceSnapshot>; 22] = [None; 22];
    let mut next_row_strip_id = None;
    let mut next_column_strip_id = None;
    let mut storage_version_pre_bnc = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        // Sparse compatibility routing keeps the metadata-only HeaderStorage
        // and TableRBTree envelopes opaque, but it still projects every
        // DataStore reference root. The graph compatibility route opts into
        // strict HeaderStorage/TileStorage traversal below while retaining
        // generated proto2 defaults for omitted envelope fields. Dense-native
        // routing still visits selected fields so their presence, framing,
        // and duplicate keys remain bounded, but defers unselected metadata
        // validation below.
        if compatibility_defaults
            && !matches!(
                field.number,
                2 | 3 | 4 | 5 | 6 | 7 | 8 | 11 | 12 | 13 | 14 | 15..=22
            )
            && !(strict_compatibility_storage && matches!(field.number, 1 | 3))
        {
            continue;
        }
        let number = usize::try_from(field.number).map_err(|_conversion| DecodeError::invalid())?;
        match field.number {
            1 => {
                let raw = field.bytes()?;
                if raw_fields[0].is_some() {
                    return Err(DecodeError::invalid());
                }
                if matches!(
                    data_store_projection,
                    DataStoreProjection::Strict
                        | DataStoreProjection::CompatibilityWithStrictStorage
                ) {
                    let _ = decode_header_storage_in(
                        raw,
                        budget,
                        child_depth,
                        visitor,
                        compatibility_defaults,
                    )?;
                } else {
                    // HeaderStorage is metadata-only for the archive-free
                    // table projection. Keep its source width and nesting in
                    // the finite ledger, but leave ownership/axis agreement
                    // to the table-dimension transaction's source proof.
                    budget.message(raw, child_depth)?;
                }
                raw_fields[0] = Some(raw);
            },
            3 => {
                let raw = field.bytes()?;
                if raw_fields[2].is_some() {
                    return Err(DecodeError::invalid());
                }
                // The ordinary compatibility envelope keeps the
                // tile-storage bytes borrowed and opaque. Its graph variant
                // opts into the strict nested route so tile ownership can be
                // streamed before publication without changing the legacy
                // reader's admission behavior.
                if data_store_projection != DataStoreProjection::Compatibility {
                    let _ = decode_tile_storage_in(raw, budget, child_depth, visitor)?;
                } else {
                    // Even while opaque, the selected nested message still
                    // participates in the aggregate size/depth ledger.
                    budget.message(raw, child_depth)?;
                }
                raw_fields[2] = Some(raw);
            },
            2 | 4 | 5 | 6 | 11 | 12 | 13 | 15..=22 => {
                let raw = field.bytes()?;
                if raw_fields[number - 1].is_some() {
                    return Err(DecodeError::invalid());
                }
                let strict_route = matches!(field.number, 2 | 4 | 5 | 6 | 11 | 12 | 17 | 19);
                if !dense_native || strict_route {
                    refs[number - 1] = Some(if compatibility_defaults {
                        decode_reference_compatibility(raw, budget, child_depth)?
                    } else {
                        decode_reference(raw, budget, child_depth)?
                    });
                } else {
                    // Dense-native metadata references are not consumed by
                    // semantic extraction. Their length-delimited framing is
                    // still checked above and their bounded payload width is
                    // charged without admitting a generated/reference value.
                    budget.message(raw, child_depth)?;
                }
                raw_fields[number - 1] = Some(raw);
            },
            7 => set_once(&mut next_row_strip_id, canonical_u32(field.varint()?)?)?,
            8 => set_once(&mut next_column_strip_id, canonical_u32(field.varint()?)?)?,
            9 | 10 => {
                let raw = field.bytes()?;
                if raw_fields[number - 1].is_some() {
                    return Err(DecodeError::invalid());
                }
                scan_opaque_message(raw, budget, child_depth)?;
                raw_fields[number - 1] = Some(raw);
            },
            14 => set_once(
                &mut storage_version_pre_bnc,
                canonical_u32(field.varint()?)?,
            )?,
            _ => {},
        }
    }
    let required_bytes = |slot: Option<&'source [u8]>| match slot {
        Some(value) => Ok(value),
        None if compatibility_defaults => Ok(&[][..]),
        None => Err(DecodeError::invalid()),
    };
    let required_metadata_bytes = |slot: Option<&'source [u8]>| match slot {
        Some(value) => Ok(value),
        None if compatibility_defaults || dense_native => Ok(&[][..]),
        None => Err(DecodeError::invalid()),
    };
    let required_reference = |slot: Option<ReferenceSnapshot>| match slot {
        Some(value) => Ok(value),
        // Dense-native recovery only defers unselected metadata envelopes.
        // Every required DataStore reference remains part of the selected
        // storage contract; an omitted route must not be synthesized as the
        // compatibility zero-ID default.
        None if compatibility_defaults => Ok(default_reference()),
        None => Err(DecodeError::invalid()),
    };
    let snapshot = DataStoreSnapshot {
        // Dense-native recovery leaves row/header metadata opaque.  Its
        // absence is therefore equivalent to the generated proto2 default;
        // selected tile and sidecar routes remain required below.
        row_headers: required_metadata_bytes(raw_fields[0])?,
        column_headers: required_reference(refs[1])?,
        tiles: required_bytes(raw_fields[2])?,
        string_table: required_reference(refs[3])?,
        style_table: required_reference(refs[4])?,
        formula_table: required_reference(refs[5])?,
        next_row_strip_id: match next_row_strip_id {
            Some(value) => value,
            None if compatibility_defaults || dense_native => 0,
            None => return Err(DecodeError::invalid()),
        },
        next_column_strip_id: match next_column_strip_id {
            Some(value) => value,
            None if compatibility_defaults || dense_native => 0,
            None => return Err(DecodeError::invalid()),
        },
        row_tile_tree: required_metadata_bytes(raw_fields[8])?,
        column_tile_tree: required_metadata_bytes(raw_fields[9])?,
        format_table_pre_bnc: required_reference(refs[10])?,
        formula_error_table: refs[11],
        merge_region_map: refs[12],
        storage_version_pre_bnc,
        deprecated_custom_format_table: refs[14],
        multiple_choice_list_format_table: refs[15],
        rich_text_table: refs[16],
        conditional_style_table: refs[17],
        comment_storage_table: refs[18],
        import_warning_set_table: refs[19],
        control_cell_spec_table: refs[20],
        format_table: refs[21],
    };
    if !compatibility_defaults && !dense_native {
        budget.message(source, depth)?;
        let view: projection::DataStoreArchiveLazyView<'_> = budget
            .options
            .buffa()
            .decode_lazy_view(source)
            .map_err(|_error| DecodeError::invalid())?;
        let raw = |field: usize| raw_fields[field - 1];
        if view.row_headers != raw(1).ok_or_else(DecodeError::invalid)?
            || view.column_headers != raw(2).ok_or_else(DecodeError::invalid)?
            || view.tiles != raw(3).ok_or_else(DecodeError::invalid)?
            || view.string_table != raw(4).ok_or_else(DecodeError::invalid)?
            || view.style_table != raw(5).ok_or_else(DecodeError::invalid)?
            || view.formula_table != raw(6).ok_or_else(DecodeError::invalid)?
            || view.next_row_strip_id != snapshot.next_row_strip_id
            || view.next_column_strip_id != snapshot.next_column_strip_id
            || view.row_tile_tree != raw(9).ok_or_else(DecodeError::invalid)?
            || view.column_tile_tree != raw(10).ok_or_else(DecodeError::invalid)?
            || view.format_table_pre_bnc != raw(11).ok_or_else(DecodeError::invalid)?
            || view.formula_error_table != raw(12)
            || view.merge_region_map != raw(13)
            || view.storage_version_pre_bnc != snapshot.storage_version_pre_bnc
            || view.deprecated_custom_format_table != raw(15)
            || view.multiple_choice_list_format_table != raw(16)
            || view.rich_text_table != raw(17)
            || view.conditional_style_table != raw(18)
            || view.comment_storage_table != raw(19)
            || view.import_warning_set_table != raw(20)
            || view.control_cell_spec_table != raw(21)
            || view.format_table != raw(22)
        {
            return Err(DecodeError::invalid());
        }
    }
    Ok(snapshot)
}

/// Decode the source-built `RichTextPayloadArchive` envelope used by table
/// cell rich-text sidecars and return its nested storage reference.
pub fn decode_rich_text_payload(
    source: &[u8],
    options: DecodeOptions,
) -> Result<RichTextPayloadSnapshot<'_>, DecodeError> {
    Ok(decode_rich_text_payload_with_report(source, options)?.0)
}

/// Decode a rich-text payload envelope and return its bounded resource report.
pub fn decode_rich_text_payload_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(RichTextPayloadSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_rich_text_payload_in(source, &mut budget, 1)?;
    Ok((snapshot, budget.report()))
}

fn decode_rich_text_payload_in<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<RichTextPayloadSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut storage = None;
    let mut range = None;
    let mut cell_owner = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => {
                let raw = field.bytes()?;
                set_once(
                    &mut storage,
                    decode_canonical_reference(raw, budget, child_depth)?,
                )?;
            },
            2 => {
                let raw = field.bytes()?;
                set_once(&mut range, raw)?;
                // Range is a known nested message, so charge its bounded
                // source width and framing without materializing its values.
                budget.message(raw, child_depth)?;
            },
            3 => {
                let raw = field.bytes()?;
                set_once(&mut cell_owner, raw)?;
                // Historical readers require the cell-owner envelope to be
                // present and length-delimited, but admit an empty CellID
                // message as its generated default. Preserve that behavior
                // while charging the nested source width.
                budget.message(raw, child_depth)?;
            },
            _ => {},
        }
    }
    Ok(RichTextPayloadSnapshot {
        storage: storage.ok_or_else(DecodeError::invalid)?,
        range,
        cell_owner: cell_owner.ok_or_else(DecodeError::invalid)?,
    })
}
