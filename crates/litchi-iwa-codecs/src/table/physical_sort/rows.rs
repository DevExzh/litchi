use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, FieldSpan, HeaderRecord, HeaderSnapshot,
    RewriteReport, RewriteRequirements, RowMove, TileRowInfoSnapshot, TileRowRecord, TileSnapshot,
    append_replaced_length_delimited_field, append_replaced_varint_field, canonical_bool,
    canonical_u32, encoded_varint_len, fmt, header_snapshot, nested_varint_rewrite_sizes,
    next_field, parity_header, parity_header_bucket, parity_tile, parity_tile_row,
    replace_size_parts, rewrite_work_upper_bound, set_once, try_reserve_exact,
    validate_requirements, validate_values_within_limit,
};

/// Prepare a tile's row repeated-field rewrite.
///
/// Present row records must have globally unique indexes and the highest
/// present index must be `num_rows - 1`; gaps below that index are valid and
/// remain sparse. Every move source must name a present record, while move
/// destinations form a unique in-range set together with untouched records.
pub fn plan_tile_rows_rewrite<'source>(
    source: &'source [u8],
    row_index_limit: u32,
    moves: &[RowMove],
    options: DecodeOptions,
) -> Result<PreparedTileRowsRewrite<'source>, DecodeError> {
    if row_index_limit == 0 {
        return Err(DecodeError::invalid());
    }
    let mut budget = Budget::new(source, options)?;
    let (tile, records, num_rows_span) =
        decode_tile_for_rewrite(source, row_index_limit, &mut budget, 1)?;
    if moves.len() > options.max_records {
        return Err(DecodeError::limited(DecodeLimit::Records {
            observed: moves.len(),
            maximum: options.max_records,
        }));
    }
    let mut ordered_moves = Vec::new();
    try_reserve_exact(&mut ordered_moves, moves.len())?;
    ordered_moves.extend_from_slice(moves);
    ordered_moves.sort_unstable_by_key(|movement| movement.source_index);
    let mut available_indices = Vec::new();
    try_reserve_exact(&mut available_indices, records.len())?;
    available_indices.extend(
        records
            .iter()
            .map(|record| record.snapshot.tile_row_index()),
    );
    available_indices.sort_unstable();
    validate_move_list(&ordered_moves, row_index_limit, &available_indices)?;

    let mut destinations = Vec::new();
    try_reserve_exact(&mut destinations, records.len())?;
    for record in &records {
        let destination = move_for(&ordered_moves, record.snapshot.tile_row_index())
            .unwrap_or(record.snapshot.tile_row_index());
        destinations.push(destination);
    }
    validate_values_within_limit(&destinations, row_index_limit)?;

    let mut desired_order = Vec::new();
    try_reserve_exact(&mut desired_order, records.len())?;
    desired_order.extend(0..records.len());
    if destinations
        .iter()
        .zip(records.iter())
        .any(|(destination, record)| *destination != record.snapshot.tile_row_index())
    {
        desired_order.sort_unstable_by_key(|index| (destinations[*index], *index));
        if desired_order
            .windows(2)
            .any(|pair| destinations[pair[0]] == destinations[pair[1]])
        {
            return Err(DecodeError::invalid());
        }
    }
    let new_num_rows = destinations.iter().copied().max().map_or(Ok(0), |row| {
        row.checked_add(1).ok_or_else(DecodeError::invalid)
    })?;
    let old_num_rows = tile.num_rows;
    let mut output_bytes = source.len();
    let mut changed_records = 0usize;
    let mut changed_row_bytes = 0usize;
    for (record_index, record) in records.iter().enumerate() {
        let destination = destinations[record_index];
        if destination != record.snapshot.tile_row_index() {
            changed_records = changed_records
                .checked_add(1)
                .ok_or_else(DecodeError::invalid)?;
            let original_index = encoded_varint_len(u64::from(record.snapshot.tile_row_index()));
            let replacement_index = encoded_varint_len(u64::from(destination));
            let payload_len = record
                .payload_end
                .checked_sub(record.payload_start)
                .ok_or_else(DecodeError::invalid)?;
            let (new_payload_len, original_length, replacement_length) =
                nested_varint_rewrite_sizes(payload_len, original_index, replacement_index)?;
            if new_payload_len > options.max_message_bytes {
                return Err(DecodeError::limited(DecodeLimit::Bytes {
                    observed: new_payload_len,
                    maximum: options.max_message_bytes,
                }));
            }
            output_bytes = replace_size_parts(
                output_bytes,
                [original_index, original_length],
                [replacement_index, replacement_length],
            )?;
            changed_row_bytes = changed_row_bytes
                .checked_add(new_payload_len.max(payload_len))
                .and_then(|value| value.checked_add(replacement_length.max(original_length)))
                .ok_or_else(DecodeError::invalid)?;
        }
    }
    if new_num_rows != old_num_rows {
        output_bytes = output_bytes
            .checked_add(encoded_varint_len(u64::from(new_num_rows)))
            .and_then(|value| value.checked_sub(encoded_varint_len(u64::from(old_num_rows))))
            .ok_or_else(DecodeError::invalid)?;
    }
    let has_unknown_fields = budget.has_unknown_fields();
    if has_unknown_fields && (changed_records != 0 || new_num_rows != old_num_rows) {
        return Err(DecodeError::invalid());
    }
    let fields = budget.fields;
    let records_count = records.len();
    let elements = records_count;
    let work_bytes = rewrite_work_upper_bound(
        source.len(),
        output_bytes,
        records_count,
        moves.len(),
        changed_row_bytes,
    )?;
    let requirements = RewriteRequirements {
        source: budget.report(),
        output_bytes,
        work_bytes,
        fields,
        records: records_count,
        elements,
    };
    validate_requirements(requirements, options)?;
    Ok(PreparedTileRowsRewrite {
        source,
        tile,
        records,
        num_rows_span,
        destinations,
        desired_order,
        has_unknown_fields,
        requirements,
    })
}

/// Execute a validated tile-row plan and revalidate the candidate.
pub fn execute_tile_rows_rewrite(
    plan: PreparedTileRowsRewrite<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    validate_requirements(plan.requirements, options)?;
    let changed_records = plan
        .destinations
        .iter()
        .zip(plan.records.iter())
        .filter(|(destination, record)| **destination != record.snapshot.tile_row_index())
        .count();
    if plan.has_unknown_fields && changed_records != 0 {
        return Err(DecodeError::invalid());
    }
    let output = assemble_tile_rows(&plan, options)?;
    let mut verification_budget = Budget::new(&output, options)?;
    let (_tile, _records, _span) =
        decode_tile_for_rewrite(&output, u32::MAX, &mut verification_budget, 1)?;
    let result = verification_budget.report();
    Ok((
        output,
        RewriteReport {
            source: plan.requirements.source,
            result,
            output_bytes: plan.requirements.output_bytes,
            changed_records,
        },
    ))
}

/// One-shot tile-row rewrite convenience wrapper.
pub fn rewrite_tile_rows(
    source: &[u8],
    row_index_limit: u32,
    moves: &[RowMove],
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let plan = plan_tile_rows_rewrite(source, row_index_limit, moves, options)?;
    execute_tile_rows_rewrite(plan, options)
}

/// Prepare a header bucket's row-record rewrite.
///
/// Header records may be sparse: only present records are retained and the
/// record count is never inflated to fill gaps. Source and destination
/// indexes are globally unique and bounded by `row_index_limit`; every move
/// source must name one of the present records.
pub fn plan_header_storage_bucket_rows<'source>(
    source: &'source [u8],
    row_index_limit: u32,
    moves: &[RowMove],
    options: DecodeOptions,
) -> Result<PreparedHeaderRowsRewrite<'source>, DecodeError> {
    if row_index_limit == 0 {
        return Err(DecodeError::invalid());
    }
    let mut budget = Budget::new(source, options)?;
    let (bucket, records) =
        decode_header_bucket_for_rewrite(source, row_index_limit, &mut budget, 1)?;
    if moves.len() > options.max_records {
        return Err(DecodeError::limited(DecodeLimit::Records {
            observed: moves.len(),
            maximum: options.max_records,
        }));
    }
    let mut ordered_moves = Vec::new();
    try_reserve_exact(&mut ordered_moves, moves.len())?;
    ordered_moves.extend_from_slice(moves);
    ordered_moves.sort_unstable_by_key(|movement| movement.source_index);
    let mut available_indices = Vec::new();
    try_reserve_exact(&mut available_indices, records.len())?;
    available_indices.extend(records.iter().map(|record| record.snapshot.index()));
    available_indices.sort_unstable();
    validate_move_list(&ordered_moves, row_index_limit, &available_indices)?;
    let mut destinations = Vec::new();
    try_reserve_exact(&mut destinations, records.len())?;
    for record in &records {
        destinations.push(
            move_for(&ordered_moves, record.snapshot.index()).unwrap_or(record.snapshot.index()),
        );
    }
    validate_values_within_limit(&destinations, row_index_limit)?;
    let mut desired_order = Vec::new();
    try_reserve_exact(&mut desired_order, records.len())?;
    desired_order.extend(0..records.len());
    if destinations
        .iter()
        .zip(records.iter())
        .any(|(destination, record)| *destination != record.snapshot.index())
    {
        desired_order.sort_unstable_by_key(|index| (destinations[*index], *index));
        if desired_order
            .windows(2)
            .any(|pair| destinations[pair[0]] == destinations[pair[1]])
        {
            return Err(DecodeError::invalid());
        }
    }
    let mut output_bytes = source.len();
    let mut changed_records = 0usize;
    let mut changed_row_bytes = 0usize;
    for (record_index, record) in records.iter().enumerate() {
        let destination = destinations[record_index];
        if destination != record.snapshot.index() {
            changed_records = changed_records
                .checked_add(1)
                .ok_or_else(DecodeError::invalid)?;
            let original_index = encoded_varint_len(u64::from(record.snapshot.index()));
            let replacement_index = encoded_varint_len(u64::from(destination));
            let payload_len = record
                .payload_end
                .checked_sub(record.payload_start)
                .ok_or_else(DecodeError::invalid)?;
            let (new_payload_len, original_length, replacement_length) =
                nested_varint_rewrite_sizes(payload_len, original_index, replacement_index)?;
            if new_payload_len > options.max_message_bytes {
                return Err(DecodeError::limited(DecodeLimit::Bytes {
                    observed: new_payload_len,
                    maximum: options.max_message_bytes,
                }));
            }
            output_bytes = replace_size_parts(
                output_bytes,
                [original_index, original_length],
                [replacement_index, replacement_length],
            )?;
            changed_row_bytes = changed_row_bytes
                .checked_add(new_payload_len.max(payload_len))
                .and_then(|value| value.checked_add(replacement_length.max(original_length)))
                .ok_or_else(DecodeError::invalid)?;
        }
    }
    let has_unknown_fields = budget.has_unknown_fields();
    if has_unknown_fields && changed_records != 0 {
        return Err(DecodeError::invalid());
    }
    let requirements = RewriteRequirements {
        source: budget.report(),
        output_bytes,
        work_bytes: rewrite_work_upper_bound(
            source.len(),
            output_bytes,
            records.len(),
            moves.len(),
            changed_row_bytes,
        )?,
        fields: budget.fields,
        records: records.len(),
        elements: records.len(),
    };
    validate_requirements(requirements, options)?;
    Ok(PreparedHeaderRowsRewrite {
        source,
        bucket,
        records,
        destinations,
        desired_order,
        has_unknown_fields,
        requirements,
    })
}

/// Execute a validated header-row plan and revalidate the candidate.
pub fn execute_header_storage_bucket_rows(
    plan: PreparedHeaderRowsRewrite<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    validate_requirements(plan.requirements, options)?;
    let changed_records = plan
        .destinations
        .iter()
        .zip(plan.records.iter())
        .filter(|(destination, record)| **destination != record.snapshot.index())
        .count();
    if plan.has_unknown_fields && changed_records != 0 {
        return Err(DecodeError::invalid());
    }
    let output = assemble_header_rows(&plan, options)?;
    let mut verification_budget = Budget::new(&output, options)?;
    let (_bucket, _records) =
        decode_header_bucket_for_rewrite(&output, u32::MAX, &mut verification_budget, 1)?;
    Ok((
        output,
        RewriteReport {
            source: plan.requirements.source,
            result: verification_budget.report(),
            output_bytes: plan.requirements.output_bytes,
            changed_records,
        },
    ))
}

/// One-shot header-row rewrite convenience wrapper.
pub fn rewrite_header_storage_bucket_rows(
    source: &[u8],
    row_index_limit: u32,
    moves: &[RowMove],
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let plan = plan_header_storage_bucket_rows(source, row_index_limit, moves, options)?;
    execute_header_storage_bucket_rows(plan, options)
}

/// Prepared source-preserving tile row rewrite.
pub struct PreparedTileRowsRewrite<'source> {
    pub(super) source: &'source [u8],
    pub(super) tile: TileSnapshot,
    records: Vec<StagedTileRow<'source>>,
    num_rows_span: FieldSpan,
    destinations: Vec<u32>,
    desired_order: Vec<usize>,
    pub(super) has_unknown_fields: bool,
    pub(super) requirements: RewriteRequirements,
}

impl fmt::Debug for PreparedTileRowsRewrite<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("PreparedTileRowsRewrite")
            .field("row_count", &self.records.len())
            .field("requirements", &self.requirements)
            .finish()
    }
}

impl PreparedTileRowsRewrite<'_> {
    #[must_use]
    pub const fn requirements(&self) -> RewriteRequirements {
        self.requirements
    }

    #[must_use]
    pub const fn tile(&self) -> TileSnapshot {
        self.tile
    }

    pub fn row_records(&self) -> impl Iterator<Item = TileRowRecord<'_>> {
        self.records.iter().map(|record| TileRowRecord {
            raw: record.payload(self.source),
            snapshot: record.snapshot,
        })
    }
}

/// Prepared source-preserving header row rewrite.
pub struct PreparedHeaderRowsRewrite<'source> {
    pub(super) source: &'source [u8],
    bucket: BucketSnapshot,
    records: Vec<StagedHeader>,
    destinations: Vec<u32>,
    desired_order: Vec<usize>,
    pub(super) has_unknown_fields: bool,
    pub(super) requirements: RewriteRequirements,
}

impl fmt::Debug for PreparedHeaderRowsRewrite<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("PreparedHeaderRowsRewrite")
            .field("header_count", &self.records.len())
            .field("requirements", &self.requirements)
            .finish()
    }
}

impl PreparedHeaderRowsRewrite<'_> {
    #[must_use]
    pub const fn requirements(&self) -> RewriteRequirements {
        self.requirements
    }

    #[must_use]
    pub const fn bucket_hash_function(&self) -> u32 {
        self.bucket.bucket_hash_function
    }

    pub fn records(&self) -> impl Iterator<Item = HeaderRecord<'_>> {
        self.records.iter().map(|record| HeaderRecord {
            raw: record.payload(self.source),
            snapshot: record.snapshot,
        })
    }
}

struct StagedTileRow<'source> {
    payload_start: usize,
    payload_end: usize,
    index_field: FieldSpan,
    snapshot: TileRowInfoSnapshot<'source>,
}

impl StagedTileRow<'_> {
    pub(super) fn payload<'source>(&self, source: &'source [u8]) -> &'source [u8] {
        &source[self.payload_start..self.payload_end]
    }
}

struct StagedHeader {
    payload_start: usize,
    payload_end: usize,
    index_field: FieldSpan,
    snapshot: HeaderSnapshot,
}

impl StagedHeader {
    pub(super) fn payload<'source>(&self, source: &'source [u8]) -> &'source [u8] {
        &source[self.payload_start..self.payload_end]
    }
}

#[derive(Debug, Clone, Copy)]
pub(super) struct BucketSnapshot {
    pub(super) bucket_hash_function: u32,
}

fn decode_tile_for_rewrite<'source>(
    source: &'source [u8],
    row_index_limit: u32,
    budget: &mut Budget,
    depth: u32,
) -> Result<(TileSnapshot, Vec<StagedTileRow<'source>>, FieldSpan), DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut max_column = None;
    let mut max_row = None;
    let mut num_cells = None;
    let mut num_rows = None;
    let mut storage_version = None;
    let mut last_saved_in_bnc = None;
    let mut should_use_wide_rows = None;
    let mut num_rows_span = None;
    let mut rows = Vec::new();
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, source.len(), budget, depth)? {
        match field.number {
            1 => set_once(&mut max_column, field.varint().and_then(canonical_u32)?)?,
            2 => set_once(&mut max_row, field.varint().and_then(canonical_u32)?)?,
            3 => set_once(&mut num_cells, field.varint().and_then(canonical_u32)?)?,
            4 => {
                set_once(&mut num_rows, field.varint().and_then(canonical_u32)?)?;
                num_rows_span = Some(field.span);
            },
            5 => {
                let payload = field.bytes()?;
                let payload_start = field.span.value_start;
                let payload_end = field.span.value_end;
                let (snapshot, index_field) =
                    decode_tile_row_info_in(payload, row_index_limit, budget, child_depth)?;
                if rows.len() >= budget.options.max_records {
                    let observed = rows.len().checked_add(1).ok_or_else(DecodeError::invalid)?;
                    return Err(DecodeError::limited(DecodeLimit::Records {
                        observed,
                        maximum: budget.options.max_records,
                    }));
                }
                let requested = rows.len().checked_add(1).ok_or_else(DecodeError::invalid)?;
                rows.try_reserve(1)
                    .map_err(|_| DecodeError::limited(DecodeLimit::Allocation { requested }))?;
                rows.push(StagedTileRow {
                    payload_start,
                    payload_end,
                    index_field,
                    snapshot,
                });
                budget.records(1)?;
            },
            6 => set_once(
                &mut storage_version,
                field.varint().and_then(canonical_u32)?,
            )?,
            7 => set_once(
                &mut last_saved_in_bnc,
                field.varint().and_then(canonical_bool)?,
            )?,
            8 => set_once(
                &mut should_use_wide_rows,
                field.varint().and_then(canonical_bool)?,
            )?,
            _ => budget.mark_unknown_field(),
        }
    }
    let tile = TileSnapshot {
        max_column: max_column.ok_or_else(DecodeError::invalid)?,
        max_row: max_row.ok_or_else(DecodeError::invalid)?,
        num_cells: num_cells.ok_or_else(DecodeError::invalid)?,
        num_rows: num_rows.ok_or_else(DecodeError::invalid)?,
        storage_version,
        last_saved_in_bnc,
        should_use_wide_rows,
    };
    let num_rows_span = num_rows_span.ok_or_else(DecodeError::invalid)?;
    if rows
        .iter()
        .any(|row| row.snapshot.tile_row_index() >= tile.num_rows)
    {
        return Err(DecodeError::invalid());
    }
    if rows
        .iter()
        .map(|row| row.snapshot.tile_row_index())
        .max()
        .map_or(Ok(0), |row| {
            row.checked_add(1).ok_or_else(DecodeError::invalid)
        })?
        != tile.num_rows
    {
        return Err(DecodeError::invalid());
    }
    parity_tile(source, tile, budget, depth)?;
    Ok((tile, rows, num_rows_span))
}

fn decode_tile_row_info_in<'source>(
    source: &'source [u8],
    row_index_limit: u32,
    budget: &mut Budget,
    depth: u32,
) -> Result<(TileRowInfoSnapshot<'source>, FieldSpan), DecodeError> {
    budget.message(source, depth)?;
    let mut tile_row_index = None;
    let mut cell_count = None;
    let mut cell_storage_buffer_pre_bnc = None;
    let mut cell_offsets_pre_bnc = None;
    let mut storage_version = None;
    let mut cell_storage_buffer = None;
    let mut cell_offsets = None;
    let mut has_wide_offsets = None;
    let mut index_span = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, source.len(), budget, depth)? {
        match field.number {
            1 => {
                let index = field.varint().and_then(canonical_u32)?;
                if index >= row_index_limit {
                    return Err(DecodeError::invalid());
                }
                set_once(&mut tile_row_index, index)?;
                index_span = Some(field.span);
            },
            2 => set_once(&mut cell_count, field.varint().and_then(canonical_u32)?)?,
            3 => set_once(&mut cell_storage_buffer_pre_bnc, field.bytes()?)?,
            4 => set_once(&mut cell_offsets_pre_bnc, field.bytes()?)?,
            5 => set_once(
                &mut storage_version,
                field.varint().and_then(canonical_u32)?,
            )?,
            6 => set_once(&mut cell_storage_buffer, field.bytes()?)?,
            7 => set_once(&mut cell_offsets, field.bytes()?)?,
            8 => set_once(
                &mut has_wide_offsets,
                field.varint().and_then(canonical_bool)?,
            )?,
            _ => budget.mark_unknown_field(),
        }
    }
    let snapshot = TileRowInfoSnapshot {
        tile_row_index: tile_row_index.ok_or_else(DecodeError::invalid)?,
        cell_count: cell_count.ok_or_else(DecodeError::invalid)?,
        cell_storage_buffer_pre_bnc: cell_storage_buffer_pre_bnc
            .ok_or_else(DecodeError::invalid)?,
        cell_offsets_pre_bnc: cell_offsets_pre_bnc.ok_or_else(DecodeError::invalid)?,
        storage_version,
        cell_storage_buffer,
        cell_offsets,
        has_wide_offsets,
    };
    parity_tile_row(source, snapshot, budget, depth)?;
    Ok((snapshot, index_span.ok_or_else(DecodeError::invalid)?))
}

fn decode_header_bucket_for_rewrite(
    source: &[u8],
    row_index_limit: u32,
    budget: &mut Budget,
    depth: u32,
) -> Result<(BucketSnapshot, Vec<StagedHeader>), DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut bucket_hash_function = None;
    let mut records = Vec::new();
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, source.len(), budget, depth)? {
        match field.number {
            1 => set_once(
                &mut bucket_hash_function,
                field.varint().and_then(canonical_u32)?,
            )?,
            2 => {
                let payload = field.bytes()?;
                let (snapshot, index_field) =
                    decode_header_in(payload, row_index_limit, budget, child_depth)?;
                if records.len() >= budget.options.max_records {
                    let observed = records
                        .len()
                        .checked_add(1)
                        .ok_or_else(DecodeError::invalid)?;
                    return Err(DecodeError::limited(DecodeLimit::Records {
                        observed,
                        maximum: budget.options.max_records,
                    }));
                }
                let requested = records
                    .len()
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?;
                records
                    .try_reserve(1)
                    .map_err(|_| DecodeError::limited(DecodeLimit::Allocation { requested }))?;
                records.push(StagedHeader {
                    payload_start: field.span.value_start,
                    payload_end: field.span.value_end,
                    index_field,
                    snapshot,
                });
                budget.records(1)?;
            },
            _ => budget.mark_unknown_field(),
        }
    }
    let bucket = BucketSnapshot {
        bucket_hash_function: bucket_hash_function.ok_or_else(DecodeError::invalid)?,
    };
    parity_header_bucket(source, bucket, budget, depth)?;
    Ok((bucket, records))
}

fn decode_header_in(
    source: &[u8],
    row_index_limit: u32,
    budget: &mut Budget,
    depth: u32,
) -> Result<(HeaderSnapshot, FieldSpan), DecodeError> {
    budget.message(source, depth)?;
    let mut index = None;
    let mut size_bits = None;
    let mut hiding_state = None;
    let mut number_of_cells = None;
    let mut cell_style = None;
    let mut text_style = None;
    let mut index_span = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, source.len(), budget, depth)? {
        match field.number {
            1 => {
                let value = field.varint().and_then(canonical_u32)?;
                if value >= row_index_limit {
                    return Err(DecodeError::invalid());
                }
                set_once(&mut index, value)?;
                index_span = Some(field.span);
            },
            2 => set_once(&mut size_bits, field.fixed32()?)?,
            3 => set_once(&mut hiding_state, field.varint().and_then(canonical_u32)?)?,
            4 => set_once(
                &mut number_of_cells,
                field.varint().and_then(canonical_u32)?,
            )?,
            5 => set_once(&mut cell_style, field.bytes()?)?,
            6 => set_once(&mut text_style, field.bytes()?)?,
            _ => budget.mark_unknown_field(),
        }
    }
    let snapshot = header_snapshot(
        index.ok_or_else(DecodeError::invalid)?,
        size_bits.ok_or_else(DecodeError::invalid)?,
        hiding_state.ok_or_else(DecodeError::invalid)?,
        number_of_cells.ok_or_else(DecodeError::invalid)?,
        cell_style,
        text_style,
    );
    parity_header(source, snapshot, budget, depth)?;
    Ok((snapshot, index_span.ok_or_else(DecodeError::invalid)?))
}

fn assemble_tile_rows(
    plan: &PreparedTileRowsRewrite<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    try_reserve_exact(&mut output, plan.requirements.output_bytes)?;
    let mut cursor = 0usize;
    let mut row_ordinal = 0usize;
    let mut num_rows_written = false;
    let new_num_rows = plan
        .destinations
        .iter()
        .copied()
        .max()
        .map_or(Ok(0), |row| {
            row.checked_add(1).ok_or_else(DecodeError::invalid)
        })?;
    let mut remaining = plan.source;
    let mut budget = Budget::new(plan.source, options)?;
    while let Some(field) = next_field(&mut remaining, plan.source.len(), &mut budget, 1)? {
        output.extend_from_slice(&plan.source[cursor..field.span.start]);
        match field.number {
            4 => {
                if num_rows_written {
                    return Err(DecodeError::invalid());
                }
                if field.span.start != plan.num_rows_span.start
                    || field.span.end != plan.num_rows_span.end
                {
                    return Err(DecodeError::invalid());
                }
                append_replaced_varint_field(
                    &mut output,
                    &plan.source[field.span.start..field.span.end],
                    field.span,
                    new_num_rows,
                )?;
                num_rows_written = true;
            },
            5 => {
                let source_index = plan
                    .desired_order
                    .get(row_ordinal)
                    .copied()
                    .ok_or_else(DecodeError::invalid)?;
                let record = plan
                    .records
                    .get(source_index)
                    .ok_or_else(DecodeError::invalid)?;
                let destination = plan
                    .destinations
                    .get(source_index)
                    .copied()
                    .ok_or_else(DecodeError::invalid)?;
                let payload = record.payload(plan.source);
                append_replaced_length_delimited_field(
                    &mut output,
                    5,
                    payload,
                    record.index_field,
                    destination,
                    options,
                )?;
                row_ordinal = row_ordinal
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?;
            },
            _ => output.extend_from_slice(&plan.source[field.span.start..field.span.end]),
        }
        cursor = field.span.end;
    }
    if !num_rows_written || row_ordinal != plan.records.len() {
        return Err(DecodeError::invalid());
    }
    output.extend_from_slice(&plan.source[cursor..]);
    if output.len() != plan.requirements.output_bytes {
        return Err(DecodeError::invalid());
    }
    Ok(output)
}

fn assemble_header_rows(
    plan: &PreparedHeaderRowsRewrite<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    try_reserve_exact(&mut output, plan.requirements.output_bytes)?;
    let mut cursor = 0usize;
    let mut row_ordinal = 0usize;
    let mut remaining = plan.source;
    let mut budget = Budget::new(plan.source, options)?;
    while let Some(field) = next_field(&mut remaining, plan.source.len(), &mut budget, 1)? {
        output.extend_from_slice(&plan.source[cursor..field.span.start]);
        if field.number == 2 {
            let source_index = plan
                .desired_order
                .get(row_ordinal)
                .copied()
                .ok_or_else(DecodeError::invalid)?;
            let record = plan
                .records
                .get(source_index)
                .ok_or_else(DecodeError::invalid)?;
            let destination = plan
                .destinations
                .get(source_index)
                .copied()
                .ok_or_else(DecodeError::invalid)?;
            append_replaced_length_delimited_field(
                &mut output,
                2,
                record.payload(plan.source),
                record.index_field,
                destination,
                options,
            )?;
            row_ordinal = row_ordinal
                .checked_add(1)
                .ok_or_else(DecodeError::invalid)?;
        } else {
            output.extend_from_slice(&plan.source[field.span.start..field.span.end]);
        }
        cursor = field.span.end;
    }
    if row_ordinal != plan.records.len() {
        return Err(DecodeError::invalid());
    }
    output.extend_from_slice(&plan.source[cursor..]);
    if output.len() != plan.requirements.output_bytes {
        return Err(DecodeError::invalid());
    }
    Ok(output)
}

fn validate_move_list(
    moves: &[RowMove],
    row_index_limit: u32,
    available_indices: &[u32],
) -> Result<(), DecodeError> {
    if moves.len() > available_indices.len() {
        return Err(DecodeError::invalid());
    }
    if moves.iter().any(|movement| {
        movement.source_index >= row_index_limit || movement.destination_index >= row_index_limit
    }) {
        return Err(DecodeError::invalid());
    }
    if available_indices.windows(2).any(|pair| pair[0] == pair[1]) {
        return Err(DecodeError::invalid());
    }
    if moves.iter().any(|movement| {
        available_indices
            .binary_search(&movement.source_index)
            .is_err()
    }) {
        return Err(DecodeError::invalid());
    }
    if moves
        .windows(2)
        .any(|pair| pair[0].source_index == pair[1].source_index)
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn move_for(moves: &[RowMove], source_index: u32) -> Option<u32> {
    moves
        .binary_search_by_key(&source_index, |movement| movement.source_index)
        .ok()
        .map(|position| moves[position].destination_index)
}
