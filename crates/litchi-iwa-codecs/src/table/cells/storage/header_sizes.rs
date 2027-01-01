use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, DecodeReport, HeaderRecord, HeaderSnapshot,
    StorageVisitor, decode_header_storage_bucket_with_report,
    decode_header_storage_bucket_with_visitor, encode_key, encode_varint, encode_varint_array,
    encoded_varint_len, fallible_copy, fmt, next_field, reserve_exact,
};

/// One source-indexed size mutation for a header-storage bucket.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct HeaderSizeEdit {
    index: u32,
    replacement_size_bits: Option<u32>,
}

impl HeaderSizeEdit {
    /// Set the exact IEEE-754 bits, inserting a canonical minimal header when
    /// the source bucket has no record for `index`.
    #[must_use]
    pub const fn set(index: u32, replacement_size_bits: u32) -> Self {
        Self {
            index,
            replacement_size_bits: Some(replacement_size_bits),
        }
    }

    /// Clear a size override. Exact canonical minimal headers are removed;
    /// non-minimal records retain all facets/unknowns and are patched to +0.
    #[must_use]
    pub const fn remove(index: u32) -> Self {
        Self {
            index,
            replacement_size_bits: None,
        }
    }

    #[must_use]
    pub const fn index(self) -> u32 {
        self.index
    }

    #[must_use]
    pub const fn replacement_size_bits(self) -> Option<u32> {
        self.replacement_size_bits
    }
}

/// Exact preflight and readback accounting for a header-size rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct HeaderSizeRewriteReport {
    source: DecodeReport,
    result: DecodeReport,
    inserted: usize,
    removed: usize,
    updated: usize,
    header_count: usize,
    edit_count: usize,
    output_bytes: usize,
    rewrite_work_bytes: usize,
}

impl HeaderSizeRewriteReport {
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }

    #[must_use]
    pub const fn result(self) -> DecodeReport {
        self.result
    }

    #[must_use]
    pub const fn inserted(self) -> usize {
        self.inserted
    }

    #[must_use]
    pub const fn removed(self) -> usize {
        self.removed
    }

    #[must_use]
    pub const fn updated(self) -> usize {
        self.updated
    }

    #[must_use]
    pub const fn header_count(self) -> usize {
        self.header_count
    }

    #[must_use]
    pub const fn edit_count(self) -> usize {
        self.edit_count
    }

    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    #[must_use]
    pub const fn rewrite_work_bytes(self) -> usize {
        self.rewrite_work_bytes
    }
}

/// Conservative result-decode resources known before output allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeResourceUpperBound {
    pub(super) source_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) references: usize,
    pub(super) reference_bytes: usize,
    pub(super) text_bytes: usize,
}

impl DecodeResourceUpperBound {
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.source_bytes
    }
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }
    #[must_use]
    pub const fn references(self) -> usize {
        self.references
    }
    #[must_use]
    pub const fn reference_bytes(self) -> usize {
        self.reference_bytes
    }
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }
}

/// All ledger requirements computed before an output buffer is reserved.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct HeaderSizeRewriteRequirements {
    source: DecodeReport,
    result_upper_bound: DecodeResourceUpperBound,
    inserted: usize,
    removed: usize,
    updated: usize,
    header_count: usize,
    edit_count: usize,
    output_bytes: usize,
    rewrite_work_bytes: usize,
}

impl HeaderSizeRewriteRequirements {
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }
    #[must_use]
    pub const fn result_upper_bound(self) -> DecodeResourceUpperBound {
        self.result_upper_bound
    }
    #[must_use]
    pub const fn inserted(self) -> usize {
        self.inserted
    }
    #[must_use]
    pub const fn removed(self) -> usize {
        self.removed
    }
    #[must_use]
    pub const fn updated(self) -> usize {
        self.updated
    }
    #[must_use]
    pub const fn header_count(self) -> usize {
        self.header_count
    }
    #[must_use]
    pub const fn edit_count(self) -> usize {
        self.edit_count
    }
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }
    #[must_use]
    pub const fn rewrite_work_bytes(self) -> usize {
        self.rewrite_work_bytes
    }
}

/// Opaque validated rewrite plan borrowing the caller-authoritative source.
pub struct HeaderSizeRewritePlan<'source> {
    source: &'source [u8],
    records: Vec<StagedHeaderRecord>,
    header_indices: Vec<u32>,
    edits: Vec<HeaderSizeEdit>,
    requirements: HeaderSizeRewriteRequirements,
}

impl fmt::Debug for HeaderSizeRewritePlan<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("HeaderSizeRewritePlan")
            .field("requirements", &self.requirements)
            .field("payloads", &"<redacted>")
            .finish()
    }
}

impl HeaderSizeRewritePlan<'_> {
    #[must_use]
    pub const fn requirements(&self) -> HeaderSizeRewriteRequirements {
        self.requirements
    }
}

/// Rewrite a batch of header-size records after strict handwritten/Buffa
/// preflight, preserving every untouched source byte and existing record order.
pub fn rewrite_header_storage_bucket_sizes(
    source: &[u8],
    dimension_limit: u32,
    edits: &[HeaderSizeEdit],
    options: DecodeOptions,
) -> Result<(Vec<u8>, HeaderSizeRewriteReport), DecodeError> {
    let plan = plan_header_storage_bucket_sizes(source, dimension_limit, edits, options)?;
    execute_header_storage_bucket_size_plan(plan, options)
}

/// Validate and budget a rewrite without allocating its output buffer.
pub fn plan_header_storage_bucket_sizes<'source>(
    source: &'source [u8],
    dimension_limit: u32,
    edits: &[HeaderSizeEdit],
    options: DecodeOptions,
) -> Result<HeaderSizeRewritePlan<'source>, DecodeError> {
    if dimension_limit == 0 {
        return Err(DecodeError::invalid());
    }

    let mut records = HeaderRecordStage::new(source);
    let (_bucket, source_report) =
        decode_header_storage_bucket_with_visitor(source, options, &mut records)?;
    let header_indices = records.validate(dimension_limit)?;
    let (preflight_output_bytes, preflight_work_bytes) = preflight_rewrite_limits(
        source_report,
        source.len(),
        records.records.len(),
        &header_indices,
        edits,
        dimension_limit,
        options,
    )?;
    let mut ordered_edits = fallible_copy(edits)?;
    ordered_edits.sort_unstable_by_key(|edit| edit.index);
    validate_sorted_edits(&ordered_edits, dimension_limit)?;
    let mut output_len = source.len();
    let mut inserted = 0usize;
    let mut removed = 0usize;
    let mut updated = 0usize;
    let mut removed_payload_bytes = 0usize;
    let mut inserted_payload_bytes = 0usize;
    for record in &records.records {
        let Some(edit) = edit_for(&ordered_edits, record.snapshot.index()) else {
            continue;
        };
        match edit.replacement_size_bits {
            Some(bits) if bits != record.snapshot.size_bits() => {
                updated = updated.checked_add(1).ok_or_else(DecodeError::invalid)?;
            },
            None if is_canonical_minimal(source, record) => {
                output_len = output_len
                    .checked_sub(record.end - record.start)
                    .ok_or_else(DecodeError::invalid)?;
                removed = removed.checked_add(1).ok_or_else(DecodeError::invalid)?;
                removed_payload_bytes = removed_payload_bytes
                    .checked_add(record.payload_end - record.payload_start)
                    .ok_or_else(DecodeError::invalid)?;
            },
            None if record.snapshot.size_bits() != 0 => {
                updated = updated.checked_add(1).ok_or_else(DecodeError::invalid)?;
            },
            _ => {},
        }
    }
    for edit in &ordered_edits {
        if let Some(bits) = edit.replacement_size_bits
            && header_indices.binary_search(&edit.index).is_err()
        {
            let (_, payload_len) = canonical_minimal_header(edit.index, bits);
            output_len = output_len
                .checked_add(encoded_header_field_length(payload_len)?)
                .ok_or_else(DecodeError::invalid)?;
            inserted = inserted.checked_add(1).ok_or_else(DecodeError::invalid)?;
            inserted_payload_bytes = inserted_payload_bytes
                .checked_add(payload_len)
                .ok_or_else(DecodeError::invalid)?;
        }
    }
    if output_len > options.max_message_bytes
        || output_len
            > usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_| DecodeError::invalid())?
    {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: output_len,
            maximum: options.max_message_bytes,
        }));
    }
    debug_assert!(output_len <= preflight_output_bytes);
    debug_assert!(
        rewrite_work_upper_bound(
            source.len(),
            output_len,
            records.records.len(),
            ordered_edits.len(),
        )
        .is_ok_and(|work| work <= preflight_work_bytes)
    );
    let result_upper_bound = result_decode_upper_bound(
        source_report,
        source.len(),
        output_len,
        inserted,
        removed,
        inserted_payload_bytes,
        removed_payload_bytes,
    )?;
    validate_result_ceiling(result_upper_bound, options)?;
    let requirements = HeaderSizeRewriteRequirements {
        source: source_report,
        result_upper_bound,
        inserted,
        removed,
        updated,
        header_count: records.records.len(),
        edit_count: ordered_edits.len(),
        output_bytes: output_len,
        rewrite_work_bytes: rewrite_work_upper_bound(
            source.len(),
            output_len,
            records.records.len(),
            ordered_edits.len(),
        )?,
    };
    Ok(HeaderSizeRewritePlan {
        source,
        records: records.records,
        header_indices,
        edits: ordered_edits,
        requirements,
    })
}

/// Execute a validated plan after refusing insufficient result ceilings and
/// before reserving the exact output allocation.
pub fn execute_header_storage_bucket_size_plan(
    plan: HeaderSizeRewritePlan<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, HeaderSizeRewriteReport), DecodeError> {
    validate_result_ceiling(plan.requirements.result_upper_bound, options)?;
    let result = assemble_rewritten_bucket(
        plan.source,
        &plan.records,
        &plan.header_indices,
        &plan.edits,
        plan.requirements.output_bytes,
        options,
    )?;
    let (_bucket, result_report) = decode_header_storage_bucket_with_report(&result, options)?;
    let requirements = plan.requirements;
    Ok((
        result,
        HeaderSizeRewriteReport {
            source: requirements.source,
            result: result_report,
            inserted: requirements.inserted,
            removed: requirements.removed,
            updated: requirements.updated,
            header_count: requirements.header_count,
            edit_count: requirements.edit_count,
            output_bytes: requirements.output_bytes,
            rewrite_work_bytes: requirements.rewrite_work_bytes,
        },
    ))
}

struct StagedHeaderRecord {
    start: usize,
    end: usize,
    payload_start: usize,
    payload_end: usize,
    snapshot: HeaderSnapshot,
}

struct HeaderRecordStage {
    source_start: *const u8,
    source_len: usize,
    records: Vec<StagedHeaderRecord>,
}

impl HeaderRecordStage {
    fn new(source: &[u8]) -> Self {
        Self {
            source_start: source.as_ptr(),
            source_len: source.len(),
            records: Vec::new(),
        }
    }
}

impl HeaderRecordStage {
    fn validate(&self, dimension_limit: u32) -> Result<Vec<u32>, DecodeError> {
        let mut indices = Vec::new();
        reserve_exact(&mut indices, self.records.len())?;
        indices.extend(self.records.iter().map(|record| record.snapshot.index()));
        indices.sort_unstable();
        if indices
            .last()
            .is_some_and(|index| *index >= dimension_limit)
            || indices.windows(2).any(|pair| pair[0] == pair[1])
        {
            return Err(DecodeError::invalid());
        }
        Ok(indices)
    }
}

impl StorageVisitor for HeaderRecordStage {
    fn visit_header_record(&mut self, record: HeaderRecord<'_>) -> Result<(), DecodeError> {
        let payload_start = (record.raw().as_ptr() as usize)
            .checked_sub(self.source_start as usize)
            .ok_or_else(DecodeError::invalid)?;
        let payload_end = payload_start
            .checked_add(record.raw().len())
            .filter(|end| *end <= self.source_len)
            .ok_or_else(DecodeError::invalid)?;
        let prefix = protobuf_length_delimited_prefix_len(record.raw().len())?;
        let start = payload_start
            .checked_sub(prefix)
            .ok_or_else(DecodeError::invalid)?;
        self.records
            .try_reserve(1)
            .map_err(|_| DecodeError::limited(DecodeLimit::Allocation { requested: 1 }))?;
        self.records.push(StagedHeaderRecord {
            start,
            end: payload_end,
            payload_start,
            payload_end,
            snapshot: record.snapshot(),
        });
        Ok(())
    }
}

fn canonical_minimal_header(index: u32, size_bits: u32) -> ([u8; 16], usize) {
    let mut output = [0u8; 16];
    let mut length = 0usize;
    length += encode_varint_array(&mut output[length..], 8);
    length += encode_varint_array(&mut output[length..], u64::from(index));
    output[length] = 21;
    length += 1;
    output[length..length + 4].copy_from_slice(&size_bits.to_le_bytes());
    length += 4;
    output[length..length + 4].copy_from_slice(&[24, 0, 32, 0]);
    length += 4;
    (output, length)
}

fn header_size_offset(source: &[u8], options: DecodeOptions) -> Result<usize, DecodeError> {
    let mut remaining = source;
    let mut offset = 0usize;
    let mut found = None;
    let mut budget = Budget::new(source, options)?;
    while !remaining.is_empty() {
        let before = remaining.len();
        let field = next_field(&mut remaining, &mut budget, 1)?.ok_or_else(DecodeError::invalid)?;
        let consumed = before
            .checked_sub(remaining.len())
            .ok_or_else(DecodeError::invalid)?;
        if field.number == 2 {
            let _ = field.fixed32()?;
            if found.replace(offset + consumed - 4).is_some() {
                return Err(DecodeError::invalid());
            }
        }
        offset = offset
            .checked_add(consumed)
            .ok_or_else(DecodeError::invalid)?;
    }
    found.ok_or_else(DecodeError::invalid)
}

fn encoded_header_field_length(payload_length: usize) -> Result<usize, DecodeError> {
    let length = u64::try_from(payload_length).map_err(|_| DecodeError::invalid())?;
    1usize
        .checked_add(encoded_varint_len(length))
        .and_then(|value| value.checked_add(payload_length))
        .ok_or_else(DecodeError::invalid)
}

pub(super) fn protobuf_length_delimited_prefix_len(
    payload_length: usize,
) -> Result<usize, DecodeError> {
    let payload = u64::try_from(payload_length).map_err(|_| DecodeError::invalid())?;
    1usize
        .checked_add(encoded_varint_len(payload))
        .ok_or_else(DecodeError::invalid)
}

fn append_header_field(output: &mut Vec<u8>, payload: &[u8]) -> Result<(), DecodeError> {
    encode_key(output, 2, 2);
    encode_varint(
        output,
        u64::try_from(payload.len()).map_err(|_| DecodeError::invalid())?,
    );
    output.extend_from_slice(payload);
    Ok(())
}

fn assemble_rewritten_bucket(
    source: &[u8],
    records: &[StagedHeaderRecord],
    header_indices: &[u32],
    edits: &[HeaderSizeEdit],
    output_len: usize,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    reserve_exact(&mut output, output_len)?;
    // Merge new indices into native order in one pass. Keep pre-existing
    // records in their original order, even in an unsorted bucket.
    let mut pending = edits.iter().peekable();
    let mut insert_before = |output: &mut Vec<u8>, index: u32| -> Result<(), DecodeError> {
        while let Some(edit) = pending.next_if(|edit| edit.index < index) {
            if let Some(bits) = edit.replacement_size_bits
                && header_indices.binary_search(&edit.index).is_err()
            {
                let (payload, length) = canonical_minimal_header(edit.index, bits);
                append_header_field(output, &payload[..length])?;
            }
        }
        Ok(())
    };
    let mut cursor = 0usize;
    for record in records {
        output.extend_from_slice(&source[cursor..record.start]);
        insert_before(&mut output, record.snapshot.index())?;
        match edit_for(edits, record.snapshot.index()) {
            None => output.extend_from_slice(&source[record.start..record.end]),
            Some(edit) => match edit.replacement_size_bits {
                None if is_canonical_minimal(source, record) => {},
                replacement => {
                    let bits = replacement.unwrap_or(0);
                    if bits == record.snapshot.size_bits() {
                        output.extend_from_slice(&source[record.start..record.end]);
                    } else {
                        let raw = &source[record.payload_start..record.payload_end];
                        let size_offset = header_size_offset(raw, options)?;
                        encode_key(&mut output, 2, 2);
                        encode_varint(
                            &mut output,
                            u64::try_from(raw.len()).map_err(|_| DecodeError::invalid())?,
                        );
                        output.extend_from_slice(&raw[..size_offset]);
                        output.extend_from_slice(&bits.to_le_bytes());
                        output.extend_from_slice(&raw[size_offset + 4..]);
                    }
                },
            },
        }
        cursor = record.end;
    }
    output.extend_from_slice(&source[cursor..]);
    insert_before(&mut output, u32::MAX)?;
    if output.len() != output_len {
        return Err(DecodeError::invalid());
    }
    Ok(output)
}

fn edit_for(edits: &[HeaderSizeEdit], index: u32) -> Option<HeaderSizeEdit> {
    edits
        .binary_search_by_key(&index, |edit| edit.index)
        .ok()
        .map(|position| edits[position])
}

fn validate_sorted_edits(
    edits: &[HeaderSizeEdit],
    dimension_limit: u32,
) -> Result<(), DecodeError> {
    if edits
        .last()
        .is_some_and(|edit| edit.index >= dimension_limit)
        || edits.windows(2).any(|pair| pair[0].index == pair[1].index)
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn preflight_rewrite_limits(
    source: DecodeReport,
    source_bytes: usize,
    header_count: usize,
    header_indices: &[u32],
    edits: &[HeaderSizeEdit],
    dimension_limit: u32,
    options: DecodeOptions,
) -> Result<(usize, usize), DecodeError> {
    let edit_count = edits.len();
    if edit_count > options.max_fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: edit_count,
            maximum: options.max_fields,
        }));
    }
    for edit in edits {
        if edit.index >= dimension_limit {
            return Err(DecodeError::invalid());
        }
    }

    // Estimate the largest output without retaining the caller's edit slice.
    // Removes and same-size updates never increase the wire width; only an
    // insertion can do so. Duplicate edits are still rejected after staging,
    // but counting each potential insertion here keeps this bound conservative
    // and makes the resource refusal happen before that staging allocation.
    let mut output_bytes = source_bytes;
    for edit in edits {
        if let Some(bits) = edit.replacement_size_bits
            && header_indices.binary_search(&edit.index).is_err()
        {
            let (_, payload_len) = canonical_minimal_header(edit.index, bits);
            output_bytes = output_bytes
                .checked_add(encoded_header_field_length(payload_len)?)
                .ok_or_else(DecodeError::invalid)?;
        }
    }
    if output_bytes > options.max_message_bytes
        || output_bytes
            > usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_| DecodeError::invalid())?
    {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: output_bytes,
            maximum: options.max_message_bytes,
        }));
    }

    let work_bytes =
        rewrite_work_upper_bound(source_bytes, output_bytes, header_count, edit_count)?;
    if work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    // The source pass has already consumed its own field budget. Only a set
    // for an absent header adds wire fields (the canonical inserted record
    // has one outer field plus four nested fields). In-place updates and
    // removals preserve or reduce the field count, so charging every edit as
    // an insertion would reject a valid rewrite when the caller deliberately
    // gives an exact field budget for the source projection.
    let inserted_fields = edits.iter().try_fold(0usize, |count, edit| {
        let additional = usize::from(
            edit.replacement_size_bits.is_some()
                && header_indices.binary_search(&edit.index).is_err(),
        )
        .checked_mul(5)
        .ok_or_else(DecodeError::invalid)?;
        count
            .checked_add(additional)
            .ok_or_else(DecodeError::invalid)
    })?;
    let result_fields = source
        .fields
        .checked_add(inserted_fields)
        .ok_or_else(DecodeError::invalid)?;
    if result_fields > options.max_fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: result_fields,
            maximum: options.max_fields,
        }));
    }
    Ok((output_bytes, work_bytes))
}

fn ceil_log2(value: usize) -> usize {
    if value <= 1 {
        0
    } else {
        usize::BITS as usize - (value - 1).leading_zeros() as usize
    }
}

fn rewrite_work_upper_bound(
    source_bytes: usize,
    output_bytes: usize,
    header_count: usize,
    edit_count: usize,
) -> Result<usize, DecodeError> {
    let header_sort = header_count
        .checked_mul(ceil_log2(header_count))
        .and_then(|work| work.checked_mul(2))
        .ok_or_else(DecodeError::invalid)?;
    let edit_sort = edit_count
        .checked_mul(ceil_log2(edit_count))
        .and_then(|work| work.checked_mul(2))
        .ok_or_else(DecodeError::invalid)?;
    let header_searches = header_count
        .checked_mul(ceil_log2(edit_count).saturating_add(1))
        .ok_or_else(DecodeError::invalid)?;
    let edit_searches = edit_count
        .checked_mul(ceil_log2(header_count).saturating_add(1))
        .ok_or_else(DecodeError::invalid)?;
    source_bytes
        .checked_add(output_bytes)
        .and_then(|work| work.checked_add(header_count))
        .and_then(|work| work.checked_add(edit_count))
        .and_then(|work| work.checked_add(header_sort))
        .and_then(|work| work.checked_add(edit_sort))
        .and_then(|work| work.checked_add(header_searches))
        .and_then(|work| work.checked_add(edit_searches))
        .ok_or_else(DecodeError::invalid)
}

fn result_decode_upper_bound(
    source: DecodeReport,
    source_bytes: usize,
    output_bytes: usize,
    inserted: usize,
    removed: usize,
    inserted_payload_bytes: usize,
    removed_payload_bytes: usize,
) -> Result<DecodeResourceUpperBound, DecodeError> {
    let fields = source
        .fields
        .checked_sub(removed.checked_mul(5).ok_or_else(DecodeError::invalid)?)
        .and_then(|value| value.checked_add(inserted.checked_mul(5)?))
        .ok_or_else(DecodeError::invalid)?;
    let work_bytes = source
        .work_bytes
        .checked_sub(
            source_bytes
                .checked_mul(2)
                .ok_or_else(DecodeError::invalid)?,
        )
        .and_then(|value| value.checked_sub(removed_payload_bytes.checked_mul(2)?))
        .and_then(|value| value.checked_add(output_bytes.checked_mul(2)?))
        .and_then(|value| value.checked_add(inserted_payload_bytes.checked_mul(2)?))
        .ok_or_else(DecodeError::invalid)?;
    Ok(DecodeResourceUpperBound {
        source_bytes: output_bytes,
        fields,
        work_bytes,
        max_depth: source.max_depth.max(if inserted == 0 { 1 } else { 2 }),
        references: source.references,
        reference_bytes: source.reference_bytes,
        text_bytes: source.text_bytes,
    })
}

pub(super) fn validate_result_ceiling(
    bound: DecodeResourceUpperBound,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if bound.source_bytes > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: bound.source_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    if bound.fields > options.max_fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: bound.fields,
            maximum: options.max_fields,
        }));
    }
    if bound.work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: bound.work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    if bound.max_depth > options.recursion_limit {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: bound.max_depth,
            maximum: options.recursion_limit,
        }));
    }
    if bound.references > options.max_references {
        return Err(DecodeError::limited(DecodeLimit::References {
            observed: bound.references,
            maximum: options.max_references,
        }));
    }
    if bound.text_bytes > options.max_text_bytes {
        return Err(DecodeError::limited(DecodeLimit::Text {
            observed: bound.text_bytes,
            maximum: options.max_text_bytes,
        }));
    }
    Ok(())
}

fn is_canonical_minimal(source: &[u8], record: &StagedHeaderRecord) -> bool {
    let (expected, length) =
        canonical_minimal_header(record.snapshot.index(), record.snapshot.size_bits());
    source[record.payload_start..record.payload_end] == expected[..length]
}
