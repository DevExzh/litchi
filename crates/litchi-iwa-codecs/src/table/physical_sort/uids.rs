use super::{
    Budget, ColumnRowUidMapSnapshot, DecodeError, DecodeLimit, DecodeOptions, RewriteReport,
    RewriteRequirements, RowUidPermutation, Uuid, append_replaced_varint_field, canonical_u32,
    decode_column_row_uid_map, encoded_varint_len, fmt, next_field, parity_uid_map,
    rewrite_work_upper_bound, set_once, try_reserve_exact, validate_requirements,
};
use litchi_iwa_protos::buffa_table_physical_sort_generated::LitchiIwaTablePhysicalSortProjection as projection;

/// Prepare a row UID map rewrite using a source-indexed destination
/// permutation. The column arrays and sorted UUID records remain untouched.
pub fn plan_column_row_uid_map_rewrite<'source>(
    source: &'source [u8],
    column_count: usize,
    row_count: usize,
    permutation: &RowUidPermutation,
    options: DecodeOptions,
) -> Result<PreparedColumnRowUidMapRewrite<'source>, DecodeError> {
    permutation.validate_len(row_count)?;
    let mut budget = Budget::new(source, options)?;
    let (snapshot, fields) =
        decode_uid_map_for_rewrite(source, column_count, row_count, &mut budget, 1)?;
    let mut row_uid_for_index = Vec::new();
    let mut row_index_for_uid = Vec::new();
    try_reserve_exact(&mut row_uid_for_index, row_count)?;
    try_reserve_exact(&mut row_index_for_uid, row_count)?;
    row_uid_for_index.resize(row_count, 0);
    row_index_for_uid.resize(row_count, 0);
    for (source_index, &destination) in permutation.destination_by_source.iter().enumerate() {
        let destination = usize::try_from(destination).map_err(|_| DecodeError::invalid())?;
        row_uid_for_index[destination] = snapshot.row_uid_for_index[source_index];
    }
    for (destination, &uid) in row_uid_for_index.iter().enumerate() {
        let uid = usize::try_from(uid).map_err(|_| DecodeError::invalid())?;
        if uid >= row_count {
            return Err(DecodeError::invalid());
        }
        row_index_for_uid[uid] = u32::try_from(destination).map_err(|_| DecodeError::invalid())?;
    }
    let mut output_bytes = source.len();
    for field in fields
        .row_index_for_uid
        .iter()
        .chain(fields.row_uid_for_index.iter())
    {
        let old = field.original_value;
        let replacement = if field.kind == UidFieldKind::RowIndexForUid {
            let index = field.ordinal;
            row_index_for_uid[index]
        } else {
            let index = field.ordinal;
            row_uid_for_index[index]
        };
        output_bytes = output_bytes
            .checked_add(encoded_varint_len(u64::from(replacement)))
            .and_then(|value| value.checked_sub(encoded_varint_len(u64::from(old))))
            .ok_or_else(DecodeError::invalid)?;
    }
    let has_unknown_fields = budget.has_unknown_fields();
    let changed = row_index_for_uid.as_slice() != snapshot.row_index_for_uid.as_slice()
        || row_uid_for_index.as_slice() != snapshot.row_uid_for_index.as_slice();
    if has_unknown_fields && changed {
        return Err(DecodeError::invalid());
    }
    let elements = column_count
        .checked_mul(6)
        .and_then(|value| {
            row_count
                .checked_mul(6)
                .and_then(|rows| value.checked_add(rows))
        })
        .ok_or_else(DecodeError::invalid)?;
    let work_bytes = rewrite_work_upper_bound(
        source.len(),
        output_bytes,
        fields
            .row_index_for_uid
            .len()
            .checked_add(fields.row_uid_for_index.len())
            .ok_or_else(DecodeError::invalid)?,
        0,
        0,
    )?;
    let records = fields
        .row_index_for_uid
        .len()
        .checked_add(fields.row_uid_for_index.len())
        .ok_or_else(DecodeError::invalid)?;
    let requirements = RewriteRequirements {
        source: budget.report(),
        output_bytes,
        work_bytes,
        fields: budget.fields,
        records,
        elements,
    };
    validate_requirements(requirements, options)?;
    Ok(PreparedColumnRowUidMapRewrite {
        source,
        snapshot,
        fields,
        row_index_for_uid,
        row_uid_for_index,
        has_unknown_fields,
        requirements,
    })
}

/// Execute a validated UID-map rewrite and strictly verify both inverse
/// arrays in the candidate bytes.
pub fn execute_column_row_uid_map_rewrite(
    plan: PreparedColumnRowUidMapRewrite<'_>,
    column_count: usize,
    row_count: usize,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    validate_requirements(plan.requirements, options)?;
    let changed_records = plan
        .fields
        .row_index_for_uid
        .iter()
        .chain(plan.fields.row_uid_for_index.iter())
        .filter(|field| {
            let replacement = if field.kind == UidFieldKind::RowIndexForUid {
                plan.row_index_for_uid[field.ordinal]
            } else {
                plan.row_uid_for_index[field.ordinal]
            };
            replacement != field.original_value
        })
        .count();
    if plan.has_unknown_fields && changed_records != 0 {
        return Err(DecodeError::invalid());
    }
    let output = assemble_uid_map(&plan, options)?;
    let (candidate, report) = decode_column_row_uid_map(&output, column_count, row_count, options)?;
    if candidate != plan.expected_snapshot() {
        return Err(DecodeError::invalid());
    }
    Ok((
        output,
        RewriteReport {
            source: plan.requirements.source,
            result: report,
            output_bytes: plan.requirements.output_bytes,
            changed_records,
        },
    ))
}

/// One-shot UID-map rewrite convenience wrapper.
pub fn rewrite_column_row_uid_map(
    source: &[u8],
    column_count: usize,
    row_count: usize,
    permutation: &RowUidPermutation,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let plan =
        plan_column_row_uid_map_rewrite(source, column_count, row_count, permutation, options)?;
    execute_column_row_uid_map_rewrite(plan, column_count, row_count, options)
}

/// Prepared source-preserving UID-map rewrite.
pub struct PreparedColumnRowUidMapRewrite<'source> {
    pub(super) source: &'source [u8],
    pub(super) snapshot: ColumnRowUidMapSnapshot,
    fields: UidFieldSpans,
    pub(super) row_index_for_uid: Vec<u32>,
    pub(super) row_uid_for_index: Vec<u32>,
    pub(super) has_unknown_fields: bool,
    pub(super) requirements: RewriteRequirements,
}

impl fmt::Debug for PreparedColumnRowUidMapRewrite<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("PreparedColumnRowUidMapRewrite")
            .field("row_count", &self.snapshot.row_count())
            .field("column_count", &self.snapshot.column_count())
            .field("requirements", &self.requirements)
            .finish()
    }
}

impl PreparedColumnRowUidMapRewrite<'_> {
    #[must_use]
    pub const fn requirements(&self) -> RewriteRequirements {
        self.requirements
    }

    #[must_use]
    pub const fn source_snapshot(&self) -> &ColumnRowUidMapSnapshot {
        &self.snapshot
    }

    #[must_use]
    pub fn row_index_for_uid(&self) -> &[u32] {
        &self.row_index_for_uid
    }

    #[must_use]
    pub fn row_uid_for_index(&self) -> &[u32] {
        &self.row_uid_for_index
    }

    fn expected_snapshot(&self) -> ColumnRowUidMapSnapshot {
        let mut expected = self.snapshot.clone();
        expected
            .row_index_for_uid
            .clone_from(&self.row_index_for_uid);
        expected
            .row_uid_for_index
            .clone_from(&self.row_uid_for_index);
        expected
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum UidFieldKind {
    RowIndexForUid,
    RowUidForIndex,
}

#[derive(Clone, Copy)]
struct StagedUidField {
    ordinal: usize,
    original_value: u32,
    kind: UidFieldKind,
}

struct UidFieldSpans {
    row_index_for_uid: Vec<StagedUidField>,
    row_uid_for_index: Vec<StagedUidField>,
}

fn decode_uid_map_for_rewrite(
    source: &[u8],
    column_count: usize,
    row_count: usize,
    budget: &mut Budget,
    depth: u32,
) -> Result<(ColumnRowUidMapSnapshot, UidFieldSpans), DecodeError> {
    let snapshot = decode_uid_map_in(source, column_count, row_count, budget, depth)?;
    let mut row_index_for_uid = Vec::new();
    let mut row_uid_for_index = Vec::new();
    try_reserve_exact(&mut row_index_for_uid, row_count)?;
    try_reserve_exact(&mut row_uid_for_index, row_count)?;
    let mut row_index_ordinal = 0usize;
    let mut row_uid_ordinal = 0usize;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, source.len(), budget, depth)? {
        match field.number {
            5 => {
                let value = field.varint().and_then(canonical_u32)?;
                let ordinal = row_index_ordinal;
                row_index_ordinal = row_index_ordinal
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?;
                row_index_for_uid.push(StagedUidField {
                    ordinal,
                    original_value: value,
                    kind: UidFieldKind::RowIndexForUid,
                });
            },
            6 => {
                let value = field.varint().and_then(canonical_u32)?;
                let ordinal = row_uid_ordinal;
                row_uid_ordinal = row_uid_ordinal
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?;
                row_uid_for_index.push(StagedUidField {
                    ordinal,
                    original_value: value,
                    kind: UidFieldKind::RowUidForIndex,
                });
            },
            _ => {},
        }
    }
    if row_index_for_uid.len() != row_count || row_uid_for_index.len() != row_count {
        return Err(DecodeError::invalid());
    }
    Ok((
        snapshot,
        UidFieldSpans {
            row_index_for_uid,
            row_uid_for_index,
        },
    ))
}

pub(super) fn decode_uid_map_in(
    source: &[u8],
    column_count: usize,
    row_count: usize,
    budget: &mut Budget,
    depth: u32,
) -> Result<ColumnRowUidMapSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let elements_upper = column_count
        .checked_mul(3)
        .and_then(|value| {
            row_count
                .checked_mul(3)
                .and_then(|rows| value.checked_add(rows))
        })
        .ok_or_else(DecodeError::invalid)?;
    if elements_upper > budget.options.max_elements {
        return Err(DecodeError::limited(DecodeLimit::Elements {
            observed: elements_upper,
            maximum: budget.options.max_elements,
        }));
    }
    let mut sorted_column_uids = Vec::new();
    let mut column_index_for_uid = Vec::new();
    let mut column_uid_for_index = Vec::new();
    let mut sorted_row_uids = Vec::new();
    let mut row_index_for_uid = Vec::new();
    let mut row_uid_for_index = Vec::new();
    try_reserve_exact(&mut sorted_column_uids, column_count)?;
    try_reserve_exact(&mut column_index_for_uid, column_count)?;
    try_reserve_exact(&mut column_uid_for_index, column_count)?;
    try_reserve_exact(&mut sorted_row_uids, row_count)?;
    try_reserve_exact(&mut row_index_for_uid, row_count)?;
    try_reserve_exact(&mut row_uid_for_index, row_count)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, source.len(), budget, depth)? {
        match field.number {
            1 => {
                if sorted_column_uids.len() >= column_count {
                    return Err(DecodeError::invalid());
                }
                let uuid_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
                let uuid = decode_uuid(field.bytes()?, budget, uuid_depth)?;
                sorted_column_uids.push(uuid);
                budget.element(1)?;
            },
            2 => {
                if column_index_for_uid.len() >= column_count {
                    return Err(DecodeError::invalid());
                }
                column_index_for_uid.push(field.varint().and_then(canonical_u32)?);
                budget.element(1)?;
            },
            3 => {
                if column_uid_for_index.len() >= column_count {
                    return Err(DecodeError::invalid());
                }
                column_uid_for_index.push(field.varint().and_then(canonical_u32)?);
                budget.element(1)?;
            },
            4 => {
                if sorted_row_uids.len() >= row_count {
                    return Err(DecodeError::invalid());
                }
                let uuid_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
                let uuid = decode_uuid(field.bytes()?, budget, uuid_depth)?;
                sorted_row_uids.push(uuid);
                budget.element(1)?;
            },
            5 => {
                if row_index_for_uid.len() >= row_count {
                    return Err(DecodeError::invalid());
                }
                row_index_for_uid.push(field.varint().and_then(canonical_u32)?);
                budget.element(1)?;
            },
            6 => {
                if row_uid_for_index.len() >= row_count {
                    return Err(DecodeError::invalid());
                }
                row_uid_for_index.push(field.varint().and_then(canonical_u32)?);
                budget.element(1)?;
            },
            _ => budget.mark_unknown_field(),
        }
    }
    if sorted_column_uids.len() != column_count
        || column_index_for_uid.len() != column_count
        || column_uid_for_index.len() != column_count
        || sorted_row_uids.len() != row_count
        || row_index_for_uid.len() != row_count
        || row_uid_for_index.len() != row_count
    {
        return Err(DecodeError::invalid());
    }
    validate_uuid_uniqueness(&sorted_column_uids)?;
    validate_uuid_uniqueness(&sorted_row_uids)?;
    validate_inverse_pair(&column_index_for_uid, &column_uid_for_index, column_count)?;
    validate_inverse_pair(&row_index_for_uid, &row_uid_for_index, row_count)?;
    parity_uid_map(source, budget, depth)?;
    Ok(ColumnRowUidMapSnapshot {
        sorted_column_uids,
        column_index_for_uid,
        column_uid_for_index,
        sorted_row_uids,
        row_index_for_uid,
        row_uid_for_index,
    })
}

fn assemble_uid_map(
    plan: &PreparedColumnRowUidMapRewrite<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    try_reserve_exact(&mut output, plan.requirements.output_bytes)?;
    let mut cursor = 0usize;
    let mut row_index_ordinal = 0usize;
    let mut row_uid_ordinal = 0usize;
    let mut remaining = plan.source;
    let mut budget = Budget::new(plan.source, options)?;
    while let Some(field) = next_field(&mut remaining, plan.source.len(), &mut budget, 1)? {
        output.extend_from_slice(&plan.source[cursor..field.span.start]);
        let replacement = match field.number {
            5 => {
                let ordinal = row_index_ordinal;
                row_index_ordinal = row_index_ordinal
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?;
                Some(
                    *plan
                        .row_index_for_uid
                        .get(ordinal)
                        .ok_or_else(DecodeError::invalid)?,
                )
            },
            6 => {
                let ordinal = row_uid_ordinal;
                row_uid_ordinal = row_uid_ordinal
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?;
                Some(
                    *plan
                        .row_uid_for_index
                        .get(ordinal)
                        .ok_or_else(DecodeError::invalid)?,
                )
            },
            _ => None,
        };
        if let Some(value) = replacement {
            append_replaced_varint_field(
                &mut output,
                &plan.source[field.span.start..field.span.end],
                field.span,
                value,
            )?;
        } else {
            output.extend_from_slice(&plan.source[field.span.start..field.span.end]);
        }
        cursor = field.span.end;
    }
    if row_index_ordinal != plan.fields.row_index_for_uid.len()
        || row_uid_ordinal != plan.fields.row_uid_for_index.len()
    {
        return Err(DecodeError::invalid());
    }
    output.extend_from_slice(&plan.source[cursor..]);
    if output.len() != plan.requirements.output_bytes {
        return Err(DecodeError::invalid());
    }
    Ok(output)
}

fn decode_uuid(source: &[u8], budget: &mut Budget, depth: u32) -> Result<Uuid, DecodeError> {
    budget.message(source, depth)?;
    let mut lower = None;
    let mut upper = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, source.len(), budget, depth)? {
        match field.number {
            1 => set_once(&mut lower, field.varint()?)?,
            2 => set_once(&mut upper, field.varint()?)?,
            _ => budget.mark_unknown_field(),
        }
    }
    let uuid = Uuid::new(
        lower.ok_or_else(DecodeError::invalid)?,
        upper.ok_or_else(DecodeError::invalid)?,
    );
    let view: projection::UuidLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    if view.lower != uuid.lower || view.upper != uuid.upper {
        return Err(DecodeError::invalid());
    }
    Ok(uuid)
}

fn validate_uuid_uniqueness(values: &[Uuid]) -> Result<(), DecodeError> {
    let mut sorted = Vec::new();
    try_reserve_exact(&mut sorted, values.len())?;
    sorted.extend_from_slice(values);
    sorted.sort_unstable_by_key(|value| (value.lower, value.upper));
    if sorted.windows(2).any(|pair| pair[0] == pair[1]) {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn validate_inverse_pair(
    index_for_uid: &[u32],
    uid_for_index: &[u32],
    count: usize,
) -> Result<(), DecodeError> {
    if index_for_uid.len() != count || uid_for_index.len() != count {
        return Err(DecodeError::invalid());
    }
    for (uid, &index_value) in index_for_uid.iter().enumerate() {
        let index = usize::try_from(index_value).map_err(|_| DecodeError::invalid())?;
        let uid = u32::try_from(uid).map_err(|_| DecodeError::invalid())?;
        if index >= count || uid_for_index[index] != uid {
            return Err(DecodeError::invalid());
        }
    }
    Ok(())
}

pub(super) fn validate_values_within_limit(
    values: &[u32],
    row_index_limit: u32,
) -> Result<(), DecodeError> {
    if values.iter().any(|value| *value >= row_index_limit) {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn validate_permutation(values: &[u32]) -> Result<(), DecodeError> {
    let mut seen = Vec::new();
    try_reserve_exact(&mut seen, values.len())?;
    seen.resize(values.len(), false);
    for value in values.iter().copied() {
        let value = usize::try_from(value).map_err(|_| DecodeError::invalid())?;
        if value >= values.len() || seen[value] {
            return Err(DecodeError::invalid());
        }
        seen[value] = true;
    }
    Ok(())
}
