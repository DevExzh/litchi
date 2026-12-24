use super::{
    Budget, DataStoreSnapshot, DecodeError, DecodeLimit, DecodeOptions, DecodeReport,
    DecodeResourceUpperBound, MAX_RECURSION, ReferenceSnapshot,
    append_length_delimited_field_length, decode_canonical_reference,
    decode_data_store_with_report, decode_table_model_with_report, encode_key, encode_varint,
    encoded_varint_len, fmt, next_field, reserve_exact, validate_result_ceiling, wire_field_span,
};

/// Exact precondition for inserting or replacing DataStore field 21
/// (`control_cell_spec_table`). `None` means that the field must be absent;
/// `Some(id)` means that one existing canonical Reference must identify `id`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ControlCellSpecTableReferenceEdit {
    expected_identifier: Option<u64>,
    replacement_identifier: u64,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum DataStoreReferenceRoute {
    CommentStorageTable,
    ControlCellSpecTable,
}

impl DataStoreReferenceRoute {
    const fn field_number(self) -> u32 {
        match self {
            Self::CommentStorageTable => 19,
            Self::ControlCellSpecTable => 21,
        }
    }

    fn snapshot_identifier(self, snapshot: DataStoreSnapshot<'_>) -> Option<u64> {
        match self {
            Self::CommentStorageTable => snapshot
                .comment_storage_table()
                .map(ReferenceSnapshot::identifier),
            Self::ControlCellSpecTable => snapshot
                .control_cell_spec_table()
                .map(ReferenceSnapshot::identifier),
        }
    }
}

impl ControlCellSpecTableReferenceEdit {
    #[must_use]
    pub const fn insert(identifier: u64) -> Self {
        Self {
            expected_identifier: None,
            replacement_identifier: identifier,
        }
    }

    #[must_use]
    pub const fn replace(expected_identifier: u64, replacement_identifier: u64) -> Self {
        Self {
            expected_identifier: Some(expected_identifier),
            replacement_identifier,
        }
    }

    #[must_use]
    pub const fn expected_identifier(self) -> Option<u64> {
        self.expected_identifier
    }

    #[must_use]
    pub const fn replacement_identifier(self) -> u64 {
        self.replacement_identifier
    }
}

/// Resource ceilings for a prepared DataStore/TableModel Reference rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct StorageReferenceRewriteExecutionLimits {
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    scratch_bytes: usize,
    allocations: usize,
}

impl StorageReferenceRewriteExecutionLimits {
    #[must_use]
    pub const fn new(
        output_bytes: usize,
        fields: usize,
        work_bytes: usize,
        max_depth: u32,
        references: usize,
        scratch_bytes: usize,
        allocations: usize,
    ) -> Self {
        Self {
            output_bytes,
            fields,
            work_bytes,
            max_depth,
            references,
            scratch_bytes,
            allocations,
        }
    }
}

/// Exact preflight ledger for a DataStore/TableModel Reference rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct StorageReferenceRewriteRequirements {
    source: DecodeReport,
    result: DecodeResourceUpperBound,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    scratch_bytes: usize,
    allocations: usize,
}

impl StorageReferenceRewriteRequirements {
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }

    #[must_use]
    pub const fn result(self) -> DecodeResourceUpperBound {
        self.result
    }

    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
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
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    #[must_use]
    pub const fn exact_limits(self) -> StorageReferenceRewriteExecutionLimits {
        StorageReferenceRewriteExecutionLimits::new(
            self.output_bytes,
            self.fields,
            self.work_bytes,
            self.max_depth,
            self.references,
            self.scratch_bytes,
            self.allocations,
        )
    }
}

/// Source, candidate, and verification accounting for a Reference rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct StorageReferenceRewriteReport {
    source: DecodeReport,
    result: DecodeReport,
    verification: DecodeReport,
    output_bytes: usize,
    work_bytes: usize,
    allocations: usize,
}

impl StorageReferenceRewriteReport {
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }

    #[must_use]
    pub const fn result(self) -> DecodeReport {
        self.result
    }

    #[must_use]
    pub const fn verification(self) -> DecodeReport {
        self.verification
    }

    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
}

/// Prepared field-21 rewrite for a DataStore envelope.
pub struct PreparedDataStoreControlCellSpecTableRewrite<'source> {
    source: &'source [u8],
    options: DecodeOptions,
    edit: ControlCellSpecTableReferenceEdit,
    route: DataStoreReferenceRoute,
    field: Option<(usize, usize, &'source [u8])>,
    requirements: StorageReferenceRewriteRequirements,
}

impl fmt::Debug for PreparedDataStoreControlCellSpecTableRewrite<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("PreparedDataStoreControlCellSpecTableRewrite")
            .field("requirements", &self.requirements)
            .field("edit", &self.edit)
            .finish()
    }
}

impl PreparedDataStoreControlCellSpecTableRewrite<'_> {
    #[must_use]
    pub const fn requirements(&self) -> StorageReferenceRewriteRequirements {
        self.requirements
    }

    #[must_use]
    pub const fn prepare_report(&self) -> DecodeReport {
        self.requirements.source
    }

    pub fn execute(
        self,
        limits: StorageReferenceRewriteExecutionLimits,
    ) -> Result<(Vec<u8>, StorageReferenceRewriteReport), DecodeError> {
        enforce_storage_reference_limits(self.requirements, limits)?;
        let mut output = Vec::new();
        reserve_exact(&mut output, self.requirements.output_bytes)?;
        assemble_reference_field_rewrite(
            &mut output,
            self.source,
            self.field.map(|(start, end, _raw)| (start, end)),
            self.route.field_number(),
            self.edit.replacement_identifier,
        )?;
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::invalid());
        }
        let (snapshot, result) = decode_data_store_with_report(&output, self.options)?;
        if self.route.snapshot_identifier(snapshot) != Some(self.edit.replacement_identifier) {
            return Err(DecodeError::invalid());
        }
        let verification = result;
        Ok((
            output,
            StorageReferenceRewriteReport {
                source: self.requirements.source,
                result,
                verification,
                output_bytes: self.requirements.output_bytes,
                work_bytes: self.requirements.work_bytes,
                allocations: self.requirements.allocations,
            },
        ))
    }
}

/// Prepare DataStore field 21 insertion/replacement without allocating a
/// candidate output buffer.
pub fn prepare_data_store_control_cell_spec_table_rewrite<'source>(
    source: &'source [u8],
    edit: ControlCellSpecTableReferenceEdit,
    options: DecodeOptions,
) -> Result<PreparedDataStoreControlCellSpecTableRewrite<'source>, DecodeError> {
    prepare_data_store_reference_rewrite(
        source,
        edit,
        options,
        DataStoreReferenceRoute::ControlCellSpecTable,
    )
}

fn prepare_data_store_reference_rewrite<'source>(
    source: &'source [u8],
    edit: ControlCellSpecTableReferenceEdit,
    options: DecodeOptions,
    route: DataStoreReferenceRoute,
) -> Result<PreparedDataStoreControlCellSpecTableRewrite<'source>, DecodeError> {
    validate_reference_edit(edit)?;
    let (_snapshot, source_report) = decode_data_store_with_report(source, options)?;
    let field_number = route.field_number();
    let field = unique_reference_field(source, field_number, options)?;
    match (edit.expected_identifier, field) {
        (None, Some((_start, _end, raw))) => {
            let mut budget = Budget::new(raw, options)?;
            let reference = decode_canonical_reference(raw, &mut budget, 2)?;
            let _ = reference;
            return Err(DecodeError::invalid());
        },
        (Some(_), None) => return Err(DecodeError::invalid()),
        _ => {},
    }
    if let (Some(expected), Some((_start, _end, raw))) = (edit.expected_identifier, field) {
        let mut budget = Budget::new(raw, options)?;
        let reference = decode_canonical_reference(raw, &mut budget, 2)?;
        if reference.identifier() != expected {
            return Err(DecodeError::invalid());
        }
    }
    let output_bytes = match field {
        Some((start, end, raw)) => {
            let replacement_len =
                patched_reference_payload_length(raw, edit.replacement_identifier)?;
            source
                .len()
                .checked_sub(end - start)
                .and_then(|length| {
                    append_length_delimited_field_length(field_number, replacement_len)
                        .ok()
                        .and_then(|field_len| length.checked_add(field_len))
                })
                .ok_or_else(DecodeError::invalid)?
        },
        None => source
            .len()
            .checked_add(append_length_delimited_field_length(
                field_number,
                canonical_reference_payload_length(edit.replacement_identifier)?,
            )?)
            .ok_or_else(DecodeError::invalid)?,
    };
    let result = reference_rewrite_upper_bound(source_report, output_bytes)?;
    validate_result_ceiling(result, options)?;
    let fields = source_report
        .fields
        .checked_add(result.fields)
        .ok_or_else(DecodeError::invalid)?;
    let references = source_report
        .references
        .checked_add(result.references)
        .ok_or_else(DecodeError::invalid)?;
    let work_bytes = source_report
        .work_bytes
        .checked_add(result.work_bytes)
        .and_then(|work| work.checked_add(source.len()))
        .ok_or_else(DecodeError::invalid)?;
    if work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    Ok(PreparedDataStoreControlCellSpecTableRewrite {
        source,
        options,
        edit,
        route,
        field,
        requirements: StorageReferenceRewriteRequirements {
            source: source_report,
            result,
            output_bytes,
            fields,
            work_bytes,
            max_depth: result.max_depth,
            references,
            scratch_bytes: 0,
            allocations: 1,
        },
    })
}

/// One-shot DataStore field-21 rewrite.
pub fn rewrite_data_store_control_cell_spec_table(
    source: &[u8],
    edit: ControlCellSpecTableReferenceEdit,
    options: DecodeOptions,
) -> Result<(Vec<u8>, StorageReferenceRewriteReport), DecodeError> {
    let plan = prepare_data_store_control_cell_spec_table_rewrite(source, edit, options)?;
    let limits = plan.requirements().exact_limits();
    plan.execute(limits)
}

/// Prepared DataStore field-19 insertion/replacement.
pub type PreparedDataStoreCommentStorageTableRewrite<'source> =
    PreparedDataStoreControlCellSpecTableRewrite<'source>;

pub fn prepare_data_store_comment_storage_table_rewrite<'source>(
    source: &'source [u8],
    edit: ControlCellSpecTableReferenceEdit,
    options: DecodeOptions,
) -> Result<PreparedDataStoreCommentStorageTableRewrite<'source>, DecodeError> {
    prepare_data_store_reference_rewrite(
        source,
        edit,
        options,
        DataStoreReferenceRoute::CommentStorageTable,
    )
}

pub fn rewrite_data_store_comment_storage_table(
    source: &[u8],
    edit: ControlCellSpecTableReferenceEdit,
    options: DecodeOptions,
) -> Result<(Vec<u8>, StorageReferenceRewriteReport), DecodeError> {
    let plan = prepare_data_store_comment_storage_table_rewrite(source, edit, options)?;
    let limits = plan.requirements().exact_limits();
    plan.execute(limits)
}

/// Prepared TableModel field-4/DataStore field-21 rewrite.
pub struct PreparedTableModelControlCellSpecTableRewrite<'source> {
    source: &'source [u8],
    options: DecodeOptions,
    data_store: PreparedDataStoreControlCellSpecTableRewrite<'source>,
    data_store_field: (usize, usize),
    requirements: StorageReferenceRewriteRequirements,
}

impl fmt::Debug for PreparedTableModelControlCellSpecTableRewrite<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("PreparedTableModelControlCellSpecTableRewrite")
            .field("requirements", &self.requirements)
            .finish()
    }
}

impl PreparedTableModelControlCellSpecTableRewrite<'_> {
    #[must_use]
    pub const fn requirements(&self) -> StorageReferenceRewriteRequirements {
        self.requirements
    }

    #[must_use]
    pub const fn prepare_report(&self) -> DecodeReport {
        self.requirements.source
    }

    pub fn execute(
        self,
        limits: StorageReferenceRewriteExecutionLimits,
    ) -> Result<(Vec<u8>, StorageReferenceRewriteReport), DecodeError> {
        enforce_storage_reference_limits(self.requirements, limits)?;
        let expected_identifier = self.data_store.edit.replacement_identifier;
        let route = self.data_store.route;
        let nested_limits = StorageReferenceRewriteExecutionLimits::new(
            self.data_store.requirements().output_bytes,
            self.data_store.requirements().fields,
            self.data_store.requirements().work_bytes,
            self.data_store.requirements().max_depth,
            self.data_store.requirements().references,
            self.data_store.requirements().scratch_bytes,
            self.data_store.requirements().allocations,
        );
        let (nested, _nested_report) = self.data_store.execute(nested_limits)?;
        let mut output = Vec::new();
        reserve_exact(&mut output, self.requirements.output_bytes)?;
        let (field_start, field_end) = self.data_store_field;
        output.extend_from_slice(&self.source[..field_start]);
        encode_key(&mut output, 4, 2);
        encode_varint(
            &mut output,
            u64::try_from(nested.len()).map_err(|_| DecodeError::invalid())?,
        );
        output.extend_from_slice(&nested);
        output.extend_from_slice(&self.source[field_end..]);
        if output.len() != self.requirements.output_bytes {
            return Err(DecodeError::invalid());
        }
        let (snapshot, result) = decode_table_model_with_report(&output, self.options)?;
        let (store, verification) =
            decode_data_store_with_report(snapshot.base_data_store(), self.options)?;
        if route.snapshot_identifier(store) != Some(expected_identifier) {
            return Err(DecodeError::invalid());
        }
        Ok((
            output,
            StorageReferenceRewriteReport {
                source: self.requirements.source,
                result,
                verification,
                output_bytes: self.requirements.output_bytes,
                work_bytes: self.requirements.work_bytes,
                allocations: self.requirements.allocations,
            },
        ))
    }
}

/// Prepare a model's nested DataStore field-21 transition.
pub fn prepare_table_model_control_cell_spec_table_rewrite<'source>(
    source: &'source [u8],
    edit: ControlCellSpecTableReferenceEdit,
    options: DecodeOptions,
) -> Result<PreparedTableModelControlCellSpecTableRewrite<'source>, DecodeError> {
    prepare_table_model_reference_rewrite(
        source,
        edit,
        options,
        DataStoreReferenceRoute::ControlCellSpecTable,
    )
}

fn prepare_table_model_reference_rewrite<'source>(
    source: &'source [u8],
    edit: ControlCellSpecTableReferenceEdit,
    options: DecodeOptions,
    route: DataStoreReferenceRoute,
) -> Result<PreparedTableModelControlCellSpecTableRewrite<'source>, DecodeError> {
    validate_reference_edit(edit)?;
    let (_model, source_report) = decode_table_model_with_report(source, options)?;
    let model_field =
        unique_length_delimited_field(source, 4, options)?.ok_or_else(DecodeError::invalid)?;
    let nested_source = model_field.2;
    let data_store = prepare_data_store_reference_rewrite(nested_source, edit, options, route)?;
    let data_store_requirements = data_store.requirements();
    let output_bytes = source
        .len()
        .checked_sub(model_field.1 - model_field.0)
        .and_then(|length| {
            append_length_delimited_field_length(4, data_store_requirements.output_bytes)
                .ok()
                .and_then(|field_len| length.checked_add(field_len))
        })
        .ok_or_else(DecodeError::invalid)?;
    let result = reference_rewrite_upper_bound(source_report, output_bytes)?;
    validate_result_ceiling(result, options)?;
    let fields = source_report
        .fields
        .checked_add(data_store_requirements.fields)
        .and_then(|fields| fields.checked_add(result.fields))
        .and_then(|fields| fields.checked_add(data_store_requirements.fields))
        .ok_or_else(DecodeError::invalid)?;
    let references = source_report
        .references
        .checked_add(data_store_requirements.references)
        .and_then(|references| references.checked_add(result.references))
        .and_then(|references| references.checked_add(data_store_requirements.references))
        .ok_or_else(DecodeError::invalid)?;
    let work_bytes = source_report
        .work_bytes
        .checked_add(data_store_requirements.work_bytes)
        .and_then(|work| work.checked_add(result.work_bytes))
        .and_then(|work| work.checked_add(data_store_requirements.work_bytes))
        .and_then(|work| work.checked_add(source.len()))
        .ok_or_else(DecodeError::invalid)?;
    if work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    Ok(PreparedTableModelControlCellSpecTableRewrite {
        source,
        options,
        data_store,
        data_store_field: (model_field.0, model_field.1),
        requirements: StorageReferenceRewriteRequirements {
            source: source_report,
            result,
            output_bytes,
            fields,
            work_bytes,
            max_depth: result.max_depth,
            references,
            scratch_bytes: data_store_requirements
                .scratch_bytes
                .checked_add(data_store_requirements.output_bytes)
                .ok_or_else(DecodeError::invalid)?,
            allocations: data_store_requirements
                .allocations
                .checked_add(1)
                .ok_or_else(DecodeError::invalid)?,
        },
    })
}

/// One-shot TableModel field-21 transition.
pub fn rewrite_table_model_control_cell_spec_table(
    source: &[u8],
    edit: ControlCellSpecTableReferenceEdit,
    options: DecodeOptions,
) -> Result<(Vec<u8>, StorageReferenceRewriteReport), DecodeError> {
    let plan = prepare_table_model_control_cell_spec_table_rewrite(source, edit, options)?;
    let limits = plan.requirements().exact_limits();
    plan.execute(limits)
}

/// Prepared TableModel field-4/DataStore field-19 insertion/replacement.
pub type PreparedTableModelCommentStorageTableRewrite<'source> =
    PreparedTableModelControlCellSpecTableRewrite<'source>;

pub fn prepare_table_model_comment_storage_table_rewrite<'source>(
    source: &'source [u8],
    edit: ControlCellSpecTableReferenceEdit,
    options: DecodeOptions,
) -> Result<PreparedTableModelCommentStorageTableRewrite<'source>, DecodeError> {
    prepare_table_model_reference_rewrite(
        source,
        edit,
        options,
        DataStoreReferenceRoute::CommentStorageTable,
    )
}

pub fn rewrite_table_model_comment_storage_table(
    source: &[u8],
    edit: ControlCellSpecTableReferenceEdit,
    options: DecodeOptions,
) -> Result<(Vec<u8>, StorageReferenceRewriteReport), DecodeError> {
    let plan = prepare_table_model_comment_storage_table_rewrite(source, edit, options)?;
    let limits = plan.requirements().exact_limits();
    plan.execute(limits)
}

fn validate_reference_edit(edit: ControlCellSpecTableReferenceEdit) -> Result<(), DecodeError> {
    if edit.replacement_identifier == 0 {
        return Err(DecodeError::invalid());
    }
    if edit.expected_identifier == Some(0) {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn canonical_reference_payload_length(identifier: u64) -> Result<usize, DecodeError> {
    if identifier == 0 {
        return Err(DecodeError::invalid());
    }
    encoded_varint_len(8)
        .checked_add(encoded_varint_len(identifier))
        .ok_or_else(DecodeError::invalid)
}

fn patched_reference_payload_length(raw: &[u8], replacement: u64) -> Result<usize, DecodeError> {
    let (start, end) = wire_field_span(raw, 1)?.ok_or_else(DecodeError::invalid)?;
    let replacement_len = encoded_varint_len(8)
        .checked_add(encoded_varint_len(replacement))
        .ok_or_else(DecodeError::invalid)?;
    raw.len()
        .checked_sub(end - start)
        .and_then(|length| length.checked_add(replacement_len))
        .ok_or_else(DecodeError::invalid)
}

fn patch_reference_identifier(
    output: &mut Vec<u8>,
    raw: &[u8],
    replacement: u64,
) -> Result<(), DecodeError> {
    let (start, end) = wire_field_span(raw, 1)?.ok_or_else(DecodeError::invalid)?;
    output.extend_from_slice(&raw[..start]);
    encode_key(output, 1, 0);
    encode_varint(output, replacement);
    output.extend_from_slice(&raw[end..]);
    Ok(())
}

fn field_payload_from_span(source: &[u8], start: usize, end: usize) -> Result<&[u8], DecodeError> {
    let mut budget = Budget::new(
        &source[start..end],
        DecodeOptions::new(
            end - start,
            usize::MAX,
            usize::MAX,
            MAX_RECURSION,
            usize::MAX,
            usize::MAX,
        ),
    )?;
    let mut remaining = &source[start..end];
    let field = next_field(&mut remaining, &mut budget, 1)?.ok_or_else(DecodeError::invalid)?;
    if !remaining.is_empty() {
        return Err(DecodeError::invalid());
    }
    field.bytes()
}

fn unique_length_delimited_field(
    source: &[u8],
    number: u32,
    options: DecodeOptions,
) -> Result<Option<(usize, usize, &[u8])>, DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let mut remaining = source;
    let mut selected = None;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let field = next_field(&mut remaining, &mut budget, 1)?.ok_or_else(DecodeError::invalid)?;
        let end = source.len() - remaining.len();
        if field.number != number {
            continue;
        }
        if selected.is_some() {
            return Err(DecodeError::invalid());
        }
        let raw = field.bytes()?;
        let mut nested_budget = Budget::new(raw, options)?;
        // Enforce the selected field's length-delimited framing and finite
        // nested extent before allowing it into a prepared plan.
        nested_budget.message(raw, 2)?;
        selected = Some((start, end, raw));
    }
    Ok(selected)
}

fn unique_reference_field(
    source: &[u8],
    number: u32,
    options: DecodeOptions,
) -> Result<Option<(usize, usize, &[u8])>, DecodeError> {
    let selected = unique_length_delimited_field(source, number, options)?;
    if let Some((_start, _end, raw)) = selected {
        let mut budget = Budget::new(raw, options)?;
        let _ = decode_canonical_reference(raw, &mut budget, 2)?;
    }
    Ok(selected)
}

fn reference_rewrite_upper_bound(
    source: DecodeReport,
    output_bytes: usize,
) -> Result<DecodeResourceUpperBound, DecodeError> {
    Ok(DecodeResourceUpperBound {
        source_bytes: output_bytes,
        fields: source.fields,
        work_bytes: source
            .work_bytes
            .checked_add(
                output_bytes
                    .checked_mul(2)
                    .ok_or_else(DecodeError::invalid)?,
            )
            .ok_or_else(DecodeError::invalid)?,
        max_depth: source.max_depth,
        references: source.references,
        reference_bytes: source.reference_bytes,
        text_bytes: source.text_bytes,
    })
}

fn assemble_reference_field_rewrite(
    output: &mut Vec<u8>,
    source: &[u8],
    field: Option<(usize, usize)>,
    number: u32,
    replacement: u64,
) -> Result<(), DecodeError> {
    if let Some((start, end)) = field {
        let raw = field_payload_from_span(source, start, end)?;
        output.extend_from_slice(&source[..start]);
        encode_key(output, number, 2);
        let payload_len = patched_reference_payload_length(raw, replacement)?;
        encode_varint(
            output,
            u64::try_from(payload_len).map_err(|_| DecodeError::invalid())?,
        );
        patch_reference_identifier(output, raw, replacement)?;
        output.extend_from_slice(&source[end..]);
    } else {
        output.extend_from_slice(source);
        let payload_len = canonical_reference_payload_length(replacement)?;
        encode_key(output, number, 2);
        encode_varint(
            output,
            u64::try_from(payload_len).map_err(|_| DecodeError::invalid())?,
        );
        encode_key(output, 1, 0);
        encode_varint(output, replacement);
    }
    Ok(())
}

fn enforce_storage_reference_limits(
    requirements: StorageReferenceRewriteRequirements,
    limits: StorageReferenceRewriteExecutionLimits,
) -> Result<(), DecodeError> {
    if requirements.output_bytes > limits.output_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: requirements.output_bytes,
            maximum: limits.output_bytes,
        }));
    }
    if requirements.fields > limits.fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: limits.fields,
        }));
    }
    if requirements.work_bytes > limits.work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: requirements.work_bytes,
            maximum: limits.work_bytes,
        }));
    }
    if requirements.max_depth > limits.max_depth {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    if requirements.references > limits.references {
        return Err(DecodeError::limited(DecodeLimit::References {
            observed: requirements.references,
            maximum: limits.references,
        }));
    }
    if requirements.scratch_bytes > limits.scratch_bytes {
        return Err(DecodeError::allocation(requirements.scratch_bytes));
    }
    if requirements.allocations > limits.allocations {
        return Err(DecodeError::allocation(requirements.allocations));
    }
    Ok(())
}
