use super::{
    AppearanceOverrides, Budget, CHILDREN_PARENT_FIELD, CHILDREN_STYLE_FIELD, DecodeError,
    DecodeLimit, DecodeOptions, DecodeReport, MAX_DEFAULT_RECURSION, MAX_REGISTRY_FACTS,
    MODEL_STYLE_FIELD, MODEL_STYLE_REFERENCE_FIELD, PROPERTIES_AUTO_RESIZE_FIELD,
    PROPERTIES_BANDED_ROWS_FIELD, PROPERTIES_BODY_HORIZONTAL_FIELD, PROPERTIES_BODY_VERTICAL_FIELD,
    PROPERTIES_FOOTER_ROW_FIELD, PROPERTIES_HEADER_COLUMN_FIELD, PROPERTIES_HEADER_ROW_FIELD,
    RewriteExecutionLimits, RewriteExecutionRequirements, SHEET_CHILDREN_FIELD, SHEET_STYLES_FIELD,
    STYLE_OVERRIDE_COUNT_FIELD, STYLE_PARENT_FIELD, STYLE_PROPERTIES_FIELD, STYLE_STYLESHEET_FIELD,
    STYLE_SUPER_FIELD, STYLE_VARIATION_FIELD, canonical_value, ensure_input, parse_children_entry,
    parse_field, scan_model, scan_stylesheet,
};

/// Canonical style variation request. The package owner supplies fresh native
/// identifiers and owns UUID/metadata registration around the returned bytes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableStyleVariationWrite {
    pub parent_identifier: u64,
    pub stylesheet_identifier: u64,
    pub overrides: AppearanceOverrides,
}

/// Owned canonical TableStyleArchive payload.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TableStyleVariationPayload {
    pub(super) bytes: Vec<u8>,
    pub(super) report: DecodeReport,
}

impl TableStyleVariationPayload {
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.bytes
    }
    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }
    #[must_use]
    pub const fn report(&self) -> DecodeReport {
        self.report
    }
}

/// Request to append one style and its identified/parent-child registry edges.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct StylesheetStyleAppend {
    pub style_identifier: u64,
    pub parent_identifier: Option<u64>,
}

/// Exact report for any prepared rewrite.
pub type RewriteReport = DecodeReport;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum RewriteKind {
    ModelStyle {
        old: u64,
        new: u64,
    },
    StylesheetAppend {
        append: StylesheetStyleAppend,
        parent_entry_exists: bool,
    },
}

/// Prepared model/style-edge or stylesheet append plan. It borrows source and
/// does not allocate the candidate output until `execute` is called.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PreparedRewrite<'source> {
    pub(super) source: &'source [u8],
    kind: RewriteKind,
    candidate_max_styles: usize,
    prepare_report: DecodeReport,
    pub(super) requirements: RewriteExecutionRequirements,
}

impl<'source> PreparedRewrite<'source> {
    #[must_use]
    pub const fn prepare_report(&self) -> DecodeReport {
        self.prepare_report
    }
    #[must_use]
    pub const fn execution_requirements(&self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Execute after all byte/field/work/allocation ceilings are checked.
    pub fn execute(
        self,
        limits: RewriteExecutionLimits,
    ) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
        validate_requirements(self.requirements, limits)?;
        let output_len = self.requirements.output_bytes;
        let mut output = Vec::new();
        output
            .try_reserve_exact(output_len)
            .map_err(|_| DecodeError::allocation(output_len))?;
        output.resize(output_len, 0);
        let assembly_work = self
            .source
            .len()
            .checked_add(output_len)
            .ok_or_else(|| DecodeError::invalid("work overflow"))?;
        match self.kind {
            RewriteKind::ModelStyle { old, new } => {
                rewrite_model_into(self.source, old, new, &mut output)?;
            },
            RewriteKind::StylesheetAppend {
                append,
                parent_entry_exists,
            } => {
                append_stylesheet_into(self.source, append, parent_entry_exists, &mut output)?;
            },
        }
        let (candidate_fields, candidate_work, candidate_depth) = match self.kind {
            RewriteKind::ModelStyle { .. } => {
                let candidate = scan_model(
                    &output,
                    limits.max_fields,
                    limits.max_work_bytes,
                    limits.max_depth,
                )?;
                (candidate.fields, candidate.work_bytes, candidate.max_depth)
            },
            RewriteKind::StylesheetAppend { .. } => {
                let candidate = scan_stylesheet(
                    &output,
                    limits.max_fields,
                    limits.max_work_bytes,
                    limits.max_depth,
                    self.candidate_max_styles,
                    None,
                )?
                .0;
                (candidate.fields, candidate.work_bytes, candidate.max_depth)
            },
        };
        let observed_fields = self.prepare_report.fields.saturating_add(candidate_fields);
        let observed_work = self
            .prepare_report
            .work_bytes
            .saturating_add(assembly_work)
            .saturating_add(candidate_work);
        if observed_fields > self.requirements.fields {
            return Err(DecodeError::limit(DecodeLimit::Fields {
                observed: observed_fields,
                maximum: self.requirements.fields,
            }));
        }
        if observed_work > self.requirements.work_bytes {
            return Err(DecodeError::limit(DecodeLimit::WorkBytes {
                observed: observed_work,
                maximum: limits.max_work_bytes,
            }));
        }
        let report = DecodeReport {
            input_bytes: self.requirements.input_bytes,
            output_bytes: output_len,
            fields: self.requirements.fields,
            work_bytes: self.requirements.work_bytes,
            max_depth: self.requirements.max_depth.max(candidate_depth),
            allocations: self.requirements.allocations,
            retained_bytes: self.requirements.retained_bytes,
            scratch_bytes: self.requirements.scratch_bytes,
        };
        Ok((output, report))
    }
}

/// Prepared TableModel style-edge rewrite alias for package-facing names.
pub type PreparedTableModelStyleRewrite<'source> = PreparedRewrite<'source>;
/// Prepared stylesheet registry append alias for package-facing names.
pub type PreparedStylesheetAppend<'source> = PreparedRewrite<'source>;

/// Prepare a source-preserving replacement of `TableModelArchive.table_style`.
pub fn prepare_table_model_style_rewrite<'source>(
    source: &'source [u8],
    old_style_identifier: u64,
    new_style_identifier: u64,
    options: DecodeOptions,
) -> Result<PreparedTableModelStyleRewrite<'source>, DecodeError> {
    ensure_input(source, options)?;
    let scan = scan_model(
        source,
        options.max_fields,
        options.max_work_bytes,
        options.recursion_limit,
    )?;
    if scan.style_identifier != old_style_identifier {
        return Err(DecodeError::invalid(
            "table model style edge does not match expected source",
        ));
    }
    let old_len = encoded_varint_len(old_style_identifier);
    let new_len = encoded_varint_len(new_style_identifier);
    let output_bytes = if new_len >= old_len {
        source
            .len()
            .checked_add(new_len - old_len)
            .ok_or_else(|| DecodeError::invalid("output overflow"))?
    } else {
        source
            .len()
            .checked_sub(old_len - new_len)
            .ok_or_else(|| DecodeError::invalid("output underflow"))?
    };
    let candidate_work = output_bytes
        .checked_add(scan.nested_reference_bytes(new_len))
        .ok_or_else(|| DecodeError::invalid("work overflow"))?;
    let requirements = RewriteExecutionRequirements {
        input_bytes: source.len(),
        output_bytes,
        fields: scan.fields.saturating_mul(2),
        work_bytes: scan
            .work_bytes
            .saturating_mul(2)
            .saturating_add(source.len())
            .saturating_add(candidate_work)
            .saturating_add(output_bytes),
        max_depth: scan.max_depth,
        // The raw-preserving encoder uses a bounded set of nested/field
        // scratch buffers before the single candidate Vec is returned.  This
        // is deliberately conservative; callers can lower the ceiling and
        // receive a typed allocation-limit failure before execute allocates.
        allocations: 16,
        retained_bytes: output_bytes,
        scratch_bytes: source
            .len()
            .checked_add(output_bytes)
            .ok_or_else(|| DecodeError::invalid("scratch overflow"))?,
    };
    validate_requirements_against_options(requirements, options)?;
    Ok(PreparedRewrite {
        source,
        kind: RewriteKind::ModelStyle {
            old: old_style_identifier,
            new: new_style_identifier,
        },
        candidate_max_styles: options.max_styles,
        prepare_report: scan.report(source.len(), 0),
        requirements,
    })
}

/// One-shot TableModel style-edge replacement.
pub fn rewrite_table_model_style(
    source: &[u8],
    old_style_identifier: u64,
    new_style_identifier: u64,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let prepared = prepare_table_model_style_rewrite(
        source,
        old_style_identifier,
        new_style_identifier,
        options,
    )?;
    let limits = prepared.execution_requirements().exact_limits();
    prepared.execute(limits)
}

/// Build a canonical variation payload without reconstructing any existing
/// source. Unknown fields are not applicable to fresh data; package owners
/// retain all old style bytes separately.
pub fn canonical_table_style_variation(
    write: TableStyleVariationWrite,
    options: DecodeOptions,
) -> Result<TableStyleVariationPayload, DecodeError> {
    if !complete_overrides(write.overrides) {
        return Err(DecodeError::invalid(
            "canonical variation requires all appearance overrides",
        ));
    }
    let properties_len = canonical_properties_len(write.overrides);
    let reference_len = |identifier: u64| varint_field_len(MODEL_STYLE_REFERENCE_FIELD, identifier);
    let parent_reference_len = reference_len(write.parent_identifier);
    let stylesheet_reference_len = reference_len(write.stylesheet_identifier);
    let parent_field_len = length_field_len(STYLE_PARENT_FIELD, parent_reference_len);
    let stylesheet_field_len = length_field_len(STYLE_STYLESHEET_FIELD, stylesheet_reference_len);
    let super_len = parent_field_len
        .checked_add(varint_field_len(STYLE_VARIATION_FIELD, 1))
        .and_then(|length| length.checked_add(stylesheet_field_len))
        .ok_or_else(|| DecodeError::invalid("variation size overflow"))?;
    let output_len = length_field_len(STYLE_SUPER_FIELD, super_len)
        .checked_add(varint_field_len(STYLE_OVERRIDE_COUNT_FIELD, 7))
        .and_then(|length| {
            length.checked_add(length_field_len(STYLE_PROPERTIES_FIELD, properties_len))
        })
        .ok_or_else(|| DecodeError::invalid("variation size overflow"))?;
    // The strict projection visits three root fields, five fields in the
    // StyleArchive super (including the two nested Reference fields), and
    // seven property scalars.  Work is the root bytes plus the nested super,
    // property, and reference field bytes visited again by those scans.
    let fields = 15usize;
    let work = output_len
        .checked_add(super_len)
        .and_then(|work| work.checked_add(properties_len))
        .and_then(|work| work.checked_add(parent_reference_len))
        .and_then(|work| work.checked_add(stylesheet_reference_len))
        .ok_or_else(|| DecodeError::invalid("variation work overflow"))?;
    if output_len > options.max_output_bytes {
        return Err(DecodeError::limit(DecodeLimit::OutputBytes {
            observed: output_len,
            maximum: options.max_output_bytes,
        }));
    }
    if fields > options.max_fields {
        return Err(DecodeError::limit(DecodeLimit::Fields {
            observed: fields,
            maximum: options.max_fields,
        }));
    }
    if work > options.max_work_bytes {
        return Err(DecodeError::limit(DecodeLimit::WorkBytes {
            observed: work,
            maximum: options.max_work_bytes,
        }));
    }
    if 3 > options.recursion_limit {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: 3,
            maximum: options.recursion_limit,
        }));
    }
    if 16 > options.max_allocations {
        return Err(DecodeError::limit(DecodeLimit::Allocations {
            observed: 16,
            maximum: options.max_allocations,
        }));
    }
    if output_len > options.max_retained_bytes {
        return Err(DecodeError::limit(DecodeLimit::RetainedBytes {
            observed: output_len,
            maximum: options.max_retained_bytes,
        }));
    }
    if output_len > options.max_scratch_bytes {
        return Err(DecodeError::limit(DecodeLimit::ScratchBytes {
            observed: output_len,
            maximum: options.max_scratch_bytes,
        }));
    }
    let properties = canonical_properties_fallible(write.overrides)?;
    let style_super = {
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(super_len)
            .map_err(|_| DecodeError::allocation(super_len))?;
        let parent_reference = reference_payload_fallible(write.parent_identifier)?;
        bytes.extend_from_slice(&length_field_fallible(
            STYLE_PARENT_FIELD,
            &parent_reference,
        )?);
        bytes.extend_from_slice(&bool_field_fallible(STYLE_VARIATION_FIELD, true)?);
        let stylesheet_reference = reference_payload_fallible(write.stylesheet_identifier)?;
        bytes.extend_from_slice(&length_field_fallible(
            STYLE_STYLESHEET_FIELD,
            &stylesheet_reference,
        )?);
        bytes
    };
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(output_len)
        .map_err(|_| DecodeError::allocation(output_len))?;
    bytes.extend_from_slice(&length_field_fallible(STYLE_SUPER_FIELD, &style_super)?);
    bytes.extend_from_slice(&varint_field_fallible(STYLE_OVERRIDE_COUNT_FIELD, 7)?);
    bytes.extend_from_slice(&length_field_fallible(STYLE_PROPERTIES_FIELD, &properties)?);
    debug_assert_eq!(bytes.len(), output_len);
    let report = DecodeReport {
        output_bytes: output_len,
        fields,
        work_bytes: work,
        max_depth: 3,
        allocations: 16,
        retained_bytes: output_len,
        scratch_bytes: output_len,
        ..Default::default()
    };
    Ok(TableStyleVariationPayload { bytes, report })
}

/// Prepare appending a style ref, identified-style entry, and parent-child
/// edge. Existing registry bytes and field order remain untouched.
pub fn prepare_stylesheet_append<'source>(
    source: &'source [u8],
    append: StylesheetStyleAppend,
    options: DecodeOptions,
) -> Result<PreparedStylesheetAppend<'source>, DecodeError> {
    ensure_input(source, options)?;
    let (scan, report) = scan_stylesheet(
        source,
        options.max_fields,
        options.max_work_bytes,
        options.recursion_limit,
        options.max_styles,
        Some(append.style_identifier),
    )?;
    if scan.style_count.saturating_add(1) > options.max_styles {
        return Err(DecodeError::limit(DecodeLimit::Styles {
            observed: scan.style_count.saturating_add(1),
            maximum: options.max_styles,
        }));
    }
    if scan.style_ids[..scan.style_ids_len].contains(&append.style_identifier) {
        return Err(DecodeError::invalid("stylesheet already contains style"));
    }
    if let Some(parent) = append.parent_identifier {
        if !scan.style_ids[..scan.style_ids_len].contains(&parent) {
            return Err(DecodeError::invalid("stylesheet parent style is missing"));
        }
    }
    let parent_entry_exists = append.parent_identifier.is_some_and(|parent| {
        scan.child_entry_parents[..scan.child_entry_parent_len].contains(&parent)
    });
    let style_reference_len = reference_payload_len(append.style_identifier);
    let style_field_len = length_field_len(SHEET_STYLES_FIELD, style_reference_len);
    let parent_edge_len = append.parent_identifier.map_or(0, |parent| {
        let edge_payload_len =
            length_field_len(CHILDREN_PARENT_FIELD, reference_payload_len(parent))
                .saturating_add(length_field_len(CHILDREN_STYLE_FIELD, style_reference_len));
        if parent_entry_exists {
            length_field_len(CHILDREN_STYLE_FIELD, style_reference_len)
        } else {
            length_field_len(SHEET_CHILDREN_FIELD, edge_payload_len)
        }
    });
    let output_bytes = source
        .len()
        .saturating_add(style_field_len)
        .saturating_add(parent_edge_len);
    // One field plus one nested identifier for `styles`. A new parent edge
    // contributes its outer field, parent/child fields, and both nested
    // reference identifiers; extending an existing edge adds only the child
    // field and its nested identifier.
    let added_fields = 2 + match append.parent_identifier {
        None => 0,
        Some(_) if parent_entry_exists => 2,
        Some(_) => 5,
    };
    let requirements = RewriteExecutionRequirements {
        input_bytes: source.len(),
        output_bytes,
        fields: report
            .fields()
            .saturating_mul(2)
            .saturating_add(added_fields),
        work_bytes: report
            .work_bytes()
            .saturating_mul(2)
            .saturating_add(source.len())
            .saturating_add(output_bytes)
            .saturating_add(output_bytes)
            .saturating_add(style_reference_len)
            .saturating_add(parent_edge_len),
        max_depth: report.max_depth().max(3),
        allocations: 24,
        retained_bytes: output_bytes,
        scratch_bytes: source
            .len()
            .checked_add(output_bytes)
            .ok_or_else(|| DecodeError::invalid("scratch overflow"))?,
    };
    validate_requirements_against_options(requirements, options)?;
    Ok(PreparedRewrite {
        source,
        kind: RewriteKind::StylesheetAppend {
            append,
            parent_entry_exists,
        },
        candidate_max_styles: options.max_styles,
        prepare_report: report,
        requirements,
    })
}

/// One-shot StylesheetArchive registry append.
pub fn append_stylesheet_style(
    source: &[u8],
    append: StylesheetStyleAppend,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    let prepared = prepare_stylesheet_append(source, append, options)?;
    let limits = prepared.execution_requirements().exact_limits();
    prepared.execute(limits)
}

fn validate_requirements_against_options(
    req: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if req.input_bytes > options.max_input_bytes {
        return Err(DecodeError::limit(DecodeLimit::InputBytes {
            observed: req.input_bytes,
            maximum: options.max_input_bytes,
        }));
    }
    if req.output_bytes > options.max_output_bytes {
        return Err(DecodeError::limit(DecodeLimit::OutputBytes {
            observed: req.output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    if req.fields > options.max_fields {
        return Err(DecodeError::limit(DecodeLimit::Fields {
            observed: req.fields,
            maximum: options.max_fields,
        }));
    }
    if req.work_bytes > options.max_work_bytes {
        return Err(DecodeError::limit(DecodeLimit::WorkBytes {
            observed: req.work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    if req.max_depth > options.recursion_limit {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: req.max_depth,
            maximum: options.recursion_limit,
        }));
    }
    if req.allocations > options.max_allocations {
        return Err(DecodeError::limit(DecodeLimit::Allocations {
            observed: req.allocations,
            maximum: options.max_allocations,
        }));
    }
    if req.retained_bytes > options.max_retained_bytes {
        return Err(DecodeError::limit(DecodeLimit::RetainedBytes {
            observed: req.retained_bytes,
            maximum: options.max_retained_bytes,
        }));
    }
    if req.scratch_bytes > options.max_scratch_bytes {
        return Err(DecodeError::limit(DecodeLimit::ScratchBytes {
            observed: req.scratch_bytes,
            maximum: options.max_scratch_bytes,
        }));
    }
    Ok(())
}

fn validate_requirements(
    req: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    validate_requirements_against_options(
        req,
        DecodeOptions::new(
            limits.max_input_bytes,
            limits.max_output_bytes,
            limits.max_fields,
            limits.max_work_bytes,
            limits.max_depth,
            usize::MAX,
        )
        .with_max_allocations(limits.max_allocations)
        .with_max_retained_bytes(limits.max_retained_bytes)
        .with_max_scratch_bytes(limits.max_scratch_bytes),
    )
}

pub(super) fn encoded_varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}
fn encode_varint(mut value: u64, output: &mut Vec<u8>) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}
#[cfg(test)]
pub(super) fn varint_field(number: u32, value: u64) -> Vec<u8> {
    let mut result = Vec::new();
    encode_varint(u64::from(number) << 3, &mut result);
    encode_varint(value, &mut result);
    result
}
fn varint_field_fallible(number: u32, value: u64) -> Result<Vec<u8>, DecodeError> {
    let capacity = varint_field_len(number, value);
    let mut result = Vec::new();
    result
        .try_reserve_exact(capacity)
        .map_err(|_| DecodeError::allocation(capacity))?;
    encode_varint(u64::from(number) << 3, &mut result);
    encode_varint(value, &mut result);
    Ok(result)
}
fn varint_field_len(number: u32, value: u64) -> usize {
    encoded_varint_len(u64::from(number) << 3) + encoded_varint_len(value)
}
#[cfg(test)]
pub(super) fn bool_field(number: u32, value: bool) -> Vec<u8> {
    varint_field(number, u64::from(value))
}
fn bool_field_fallible(number: u32, value: bool) -> Result<Vec<u8>, DecodeError> {
    varint_field_fallible(number, u64::from(value))
}
#[cfg(test)]
pub(super) fn length_field(number: u32, payload: &[u8]) -> Vec<u8> {
    let mut result = Vec::new();
    encode_varint((u64::from(number) << 3) | 2, &mut result);
    encode_varint(payload.len() as u64, &mut result);
    result.extend_from_slice(payload);
    result
}
fn length_field_fallible(number: u32, payload: &[u8]) -> Result<Vec<u8>, DecodeError> {
    let capacity = length_field_len(number, payload.len());
    let mut result = Vec::new();
    result
        .try_reserve_exact(capacity)
        .map_err(|_| DecodeError::allocation(capacity))?;
    encode_varint((u64::from(number) << 3) | 2, &mut result);
    encode_varint(payload.len() as u64, &mut result);
    result.extend_from_slice(payload);
    Ok(result)
}
fn length_field_len(number: u32, payload_len: usize) -> usize {
    encoded_varint_len((u64::from(number) << 3) | 2)
        + encoded_varint_len(payload_len as u64)
        + payload_len
}
fn reference_payload_len(identifier: u64) -> usize {
    varint_field_len(MODEL_STYLE_REFERENCE_FIELD, identifier)
}

pub(super) fn hash_identifier(bytes: &[u8]) -> u64 {
    // FNV-1a is deterministic and allocation-free.  A collision is treated
    // as a duplicate, which is conservative for a hostile registry.
    bytes.iter().fold(0xcbf2_9ce4_8422_2325, |hash, byte| {
        (hash ^ u64::from(*byte)).wrapping_mul(0x1000_0000_01b3)
    })
}
#[cfg(test)]
pub(super) fn reference_payload(identifier: u64) -> Vec<u8> {
    varint_field(MODEL_STYLE_REFERENCE_FIELD, identifier)
}
fn reference_payload_fallible(identifier: u64) -> Result<Vec<u8>, DecodeError> {
    varint_field_fallible(MODEL_STYLE_REFERENCE_FIELD, identifier)
}
#[cfg(test)]
pub(super) fn canonical_properties(overrides: AppearanceOverrides) -> Vec<u8> {
    let mut result = Vec::new();
    for (field, value) in [
        (PROPERTIES_BANDED_ROWS_FIELD, overrides.row_banding),
        (PROPERTIES_AUTO_RESIZE_FIELD, overrides.row_sizing),
        (PROPERTIES_BODY_HORIZONTAL_FIELD, overrides.body_horizontal),
        (PROPERTIES_BODY_VERTICAL_FIELD, overrides.body_vertical),
        (
            PROPERTIES_HEADER_COLUMN_FIELD,
            overrides.header_columns_horizontal,
        ),
        (PROPERTIES_HEADER_ROW_FIELD, overrides.header_rows_vertical),
        (PROPERTIES_FOOTER_ROW_FIELD, overrides.footer_rows_vertical),
    ] {
        if let Some(value) = value {
            result.extend_from_slice(&bool_field(field, value));
        }
    }
    result
}

fn canonical_properties_fallible(overrides: AppearanceOverrides) -> Result<Vec<u8>, DecodeError> {
    let capacity = canonical_properties_len(overrides);
    let mut result = Vec::new();
    result
        .try_reserve_exact(capacity)
        .map_err(|_| DecodeError::allocation(capacity))?;
    for (field, value) in [
        (PROPERTIES_BANDED_ROWS_FIELD, overrides.row_banding),
        (PROPERTIES_AUTO_RESIZE_FIELD, overrides.row_sizing),
        (PROPERTIES_BODY_HORIZONTAL_FIELD, overrides.body_horizontal),
        (PROPERTIES_BODY_VERTICAL_FIELD, overrides.body_vertical),
        (
            PROPERTIES_HEADER_COLUMN_FIELD,
            overrides.header_columns_horizontal,
        ),
        (PROPERTIES_HEADER_ROW_FIELD, overrides.header_rows_vertical),
        (PROPERTIES_FOOTER_ROW_FIELD, overrides.footer_rows_vertical),
    ] {
        if let Some(value) = value {
            result.extend_from_slice(&bool_field_fallible(field, value)?);
        }
    }
    Ok(result)
}

fn canonical_properties_len(overrides: AppearanceOverrides) -> usize {
    [
        (PROPERTIES_BANDED_ROWS_FIELD, overrides.row_banding),
        (PROPERTIES_AUTO_RESIZE_FIELD, overrides.row_sizing),
        (PROPERTIES_BODY_HORIZONTAL_FIELD, overrides.body_horizontal),
        (PROPERTIES_BODY_VERTICAL_FIELD, overrides.body_vertical),
        (
            PROPERTIES_HEADER_COLUMN_FIELD,
            overrides.header_columns_horizontal,
        ),
        (PROPERTIES_HEADER_ROW_FIELD, overrides.header_rows_vertical),
        (PROPERTIES_FOOTER_ROW_FIELD, overrides.footer_rows_vertical),
    ]
    .into_iter()
    .map(|(field, value)| value.map_or(0, |value| varint_field_len(field, u64::from(value))))
    .sum()
}

fn complete_overrides(overrides: AppearanceOverrides) -> bool {
    overrides.row_banding.is_some()
        && overrides.row_sizing.is_some()
        && overrides.body_horizontal.is_some()
        && overrides.body_vertical.is_some()
        && overrides.header_columns_horizontal.is_some()
        && overrides.header_rows_vertical.is_some()
        && overrides.footer_rows_vertical.is_some()
}

fn rewrite_model_into(
    source: &[u8],
    old: u64,
    new: u64,
    output: &mut [u8],
) -> Result<(), DecodeError> {
    let mut position = 0usize;
    let mut written = 0usize;
    let mut replaced = false;
    while position < source.len() {
        let (field, next) = parse_field(source, position)?;
        if field.number == MODEL_STYLE_FIELD {
            let payload = field.length()?;
            let nested_capacity = payload.len().saturating_add(10);
            let mut nested = Vec::new();
            nested
                .try_reserve_exact(nested_capacity)
                .map_err(|_| DecodeError::allocation(nested_capacity))?;
            let mut nested_pos = 0usize;
            while nested_pos < payload.len() {
                let (nested_field, nested_next) = parse_field(payload, nested_pos)?;
                if nested_field.number == MODEL_STYLE_REFERENCE_FIELD {
                    if replaced {
                        return Err(DecodeError::invalid("duplicate model style reference"));
                    }
                    let value = canonical_value(nested_field)?;
                    if value != old {
                        return Err(DecodeError::invalid(
                            "model style changed between prepare and execute",
                        ));
                    }
                    nested.extend_from_slice(&varint_field_fallible(
                        MODEL_STYLE_REFERENCE_FIELD,
                        new,
                    )?);
                    replaced = true;
                } else {
                    nested.extend_from_slice(nested_field.raw);
                }
                nested_pos = nested_next;
            }
            let field_bytes = length_field_fallible(MODEL_STYLE_FIELD, &nested)?;
            output[written..written + field_bytes.len()].copy_from_slice(&field_bytes);
            written += field_bytes.len();
        } else {
            output[written..written + field.raw.len()].copy_from_slice(field.raw);
            written += field.raw.len();
        }
        position = next;
    }
    if !replaced || written != output.len() {
        return Err(DecodeError::invalid(
            "model style rewrite did not replace exactly one edge",
        ));
    }
    Ok(())
}

#[cfg(test)]
pub(super) fn children_entry(parent: u64, child: u64) -> Vec<u8> {
    let mut nested = Vec::new();
    nested.extend_from_slice(&length_field(
        CHILDREN_PARENT_FIELD,
        &reference_payload(parent),
    ));
    nested.extend_from_slice(&length_field(
        CHILDREN_STYLE_FIELD,
        &reference_payload(child),
    ));
    nested
}

fn children_entry_fallible(parent: u64, child: u64) -> Result<Vec<u8>, DecodeError> {
    let parent_reference = reference_payload_fallible(parent)?;
    let child_reference = reference_payload_fallible(child)?;
    let parent_field = length_field_fallible(CHILDREN_PARENT_FIELD, &parent_reference)?;
    let child_field = length_field_fallible(CHILDREN_STYLE_FIELD, &child_reference)?;
    let capacity = parent_field.len().saturating_add(child_field.len());
    let mut nested = Vec::new();
    nested
        .try_reserve_exact(capacity)
        .map_err(|_| DecodeError::allocation(capacity))?;
    nested.extend_from_slice(&parent_field);
    nested.extend_from_slice(&child_field);
    Ok(nested)
}

fn append_stylesheet_into(
    source: &[u8],
    append: StylesheetStyleAppend,
    parent_entry_exists: bool,
    output: &mut [u8],
) -> Result<(), DecodeError> {
    // The source registry was already fully scanned and charged during
    // prepare.  This small lookup must not re-run it under the caller's
    // residual field/work ceilings (which would make exact prepared replay
    // depend on an unreported second limit).  Keep the traversal bounded by
    // the immutable source length and the codec's hard nesting/registry
    // caps; the prepared requirements own its aggregate cost.
    let lookup_options = DecodeOptions::new(
        source.len(),
        usize::MAX,
        usize::MAX,
        usize::MAX,
        MAX_DEFAULT_RECURSION,
        MAX_REGISTRY_FACTS,
    );
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(output.len())
        .map_err(|_| DecodeError::allocation(output.len()))?;
    let mut offset = 0usize;
    let mut replaced_parent = false;
    while offset < source.len() {
        let (field, next) = parse_field(source, offset)?;
        if field.number == SHEET_CHILDREN_FIELD
            && parent_entry_exists
            && append.parent_identifier.is_some()
        {
            let (parent, _, _) =
                parse_children_entry(field.length()?, 2, &mut Budget::new(lookup_options))?;
            if Some(parent) == append.parent_identifier {
                let child_reference = reference_payload_fallible(append.style_identifier)?;
                let child = length_field_fallible(CHILDREN_STYLE_FIELD, &child_reference)?;
                let edge_capacity = field.payload.len().saturating_add(child.len());
                let mut edge = Vec::new();
                edge.try_reserve_exact(edge_capacity)
                    .map_err(|_| DecodeError::allocation(edge_capacity))?;
                edge.extend_from_slice(field.payload);
                edge.extend_from_slice(&child);
                bytes.extend_from_slice(&length_field_fallible(SHEET_CHILDREN_FIELD, &edge)?);
                replaced_parent = true;
            } else {
                bytes.extend_from_slice(field.raw);
            }
        } else {
            bytes.extend_from_slice(field.raw);
        }
        offset = next;
    }
    let style_reference = reference_payload_fallible(append.style_identifier)?;
    bytes.extend_from_slice(&length_field_fallible(
        SHEET_STYLES_FIELD,
        &style_reference,
    )?);
    if append.parent_identifier.is_some() && !replaced_parent {
        let Some(parent) = append.parent_identifier else {
            return Err(DecodeError::invalid("missing stylesheet parent"));
        };
        let edge = children_entry_fallible(parent, append.style_identifier)?;
        bytes.extend_from_slice(&length_field_fallible(SHEET_CHILDREN_FIELD, &edge)?);
    }
    if bytes.len() != output.len() {
        return Err(DecodeError::invalid(
            "stylesheet output size changed during execute",
        ));
    }
    output.copy_from_slice(&bytes);
    Ok(())
}
