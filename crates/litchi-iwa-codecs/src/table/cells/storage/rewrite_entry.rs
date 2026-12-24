use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, DecodeReport, DecodeResourceUpperBound,
    MAX_RECURSION, StorageVisitor, TableDataListEntryAppend, TableDataListEntryMutation,
    TableDataListEntryPayload, TableDataListEntryRecord, TableDataListEntrySnapshot,
    TableDataListRewriteExecutionLimits, TableDataListRewriteReport,
    TableDataListRewriteRequirements, decode_table_data_list_entry_in,
    decode_table_data_list_with_report, decode_table_data_list_with_visitor, encode_key,
    encode_varint, encoded_varint_len, fmt, next_field, protobuf_length_delimited_prefix_len,
    reserve_exact, scan_opaque_message, size_of, strict_utf8, validate_result_ceiling,
};

/// Prepare one append/refcount/removal mutation for a root `TableDataList`.
///
/// Preparation performs all source and payload validation, computes a
/// conservative candidate ledger, and stages only borrowed source spans.  It
/// does not reserve the candidate output buffer.  The root list's existing
/// fields, unknown groups, segment references, and entry order are copied
/// verbatim by execution; a new entry is inserted immediately before the
/// first segment field so repeated entry/segment ordering remains canonical.
pub fn prepare_table_data_list_entry_rewrite<'source>(
    source: &'source [u8],
    mutation: TableDataListEntryMutation<'source>,
    options: DecodeOptions,
) -> Result<PreparedTableDataListEntryRewrite<'source>, DecodeError> {
    let mut stage = ListEntryRewriteStage::new(source, options);
    let (snapshot, source_report) =
        decode_table_data_list_with_visitor(source, options, &mut stage)?;
    let expected_list_type = match mutation {
        TableDataListEntryMutation::Append(value) => match value.payload {
            TableDataListEntryPayload::String(_) => 1,
            // TST.TableDataList.ListType.Format is the canonical enum value
            // 2.  Legacy archives may contain unrelated list type 7, but an
            // append must never rewrite that discriminator implicitly.
            TableDataListEntryPayload::Format(_) => 2,
            TableDataListEntryPayload::ControlCellSpec(_) => 12,
        },
        TableDataListEntryMutation::RefCount(_) | TableDataListEntryMutation::Remove(_) => {
            snapshot.list_type
        },
    };
    if snapshot.list_type != expected_list_type {
        return Err(DecodeError::invalid());
    }
    if stage.entries.iter().any(|pair| {
        stage
            .entries
            .iter()
            .filter(|other| other.snapshot.key() == pair.snapshot.key())
            .count()
            != 1
    }) {
        return Err(DecodeError::invalid());
    }

    let next_list_id_rewrite = match mutation {
        TableDataListEntryMutation::Append(value) => {
            if value.key == 0 {
                return Err(DecodeError::invalid());
            }
            if let Some(advance) = value.next_list_id_advance {
                let successor = advance
                    .expected
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?;
                if snapshot.next_list_id != advance.expected
                    || value.key != advance.expected
                    || advance.replacement != successor
                {
                    return Err(DecodeError::invalid());
                }
                let (start, end) = wire_field_span(source, 2)?.ok_or_else(DecodeError::invalid)?;
                Some(NextListIdRewriteSpan {
                    start,
                    end,
                    replacement: advance.replacement,
                })
            } else {
                None
            }
        },
        TableDataListEntryMutation::RefCount(_) | TableDataListEntryMutation::Remove(_) => None,
    };

    let payload_report = match mutation {
        TableDataListEntryMutation::Append(value) => {
            if value.ref_count == 0 || stage.has_key(value.key) {
                return Err(DecodeError::invalid());
            }
            validate_new_entry_payload(value.payload, options)?
        },
        TableDataListEntryMutation::RefCount(value) => {
            let entry = stage
                .unique_key(value.key)?
                .ok_or_else(DecodeError::invalid)?;
            if entry.snapshot.ref_count() != value.expected_ref_count
                || value.replacement_ref_count == 0
            {
                return Err(DecodeError::invalid());
            }
            DecodeReport {
                source_bytes: 0,
                fields: 0,
                work_bytes: 0,
                max_depth: 0,
                references: 0,
                reference_bytes: 0,
                text_bytes: 0,
            }
        },
        TableDataListEntryMutation::Remove(value) => {
            let entry = stage
                .unique_key(value.key)?
                .ok_or_else(DecodeError::invalid)?;
            if entry.snapshot.ref_count() != value.expected_ref_count
                || !entry_matches_payload(entry.snapshot, value.payload)
            {
                return Err(DecodeError::invalid());
            }
            DecodeReport {
                source_bytes: 0,
                fields: 0,
                work_bytes: 0,
                max_depth: 0,
                references: 0,
                reference_bytes: 0,
                text_bytes: 0,
            }
        },
    };
    let output_bytes = match mutation {
        TableDataListEntryMutation::Append(value) => {
            let appended = source
                .len()
                .checked_add(encoded_list_entry_length(value)?)
                .ok_or_else(DecodeError::invalid)?;
            if let Some(rewrite) = next_list_id_rewrite {
                let replacement_len = encoded_varint_len(16)
                    .checked_add(encoded_varint_len(u64::from(rewrite.replacement)))
                    .ok_or_else(DecodeError::invalid)?;
                appended
                    .checked_sub(rewrite.end - rewrite.start)
                    .and_then(|length| length.checked_add(replacement_len))
                    .ok_or_else(DecodeError::invalid)?
            } else {
                appended
            }
        },
        TableDataListEntryMutation::RefCount(value) => {
            let entry = stage
                .unique_key(value.key)?
                .ok_or_else(DecodeError::invalid)?;
            source
                .len()
                .checked_sub(entry.end - entry.start)
                .and_then(|length| {
                    let patched =
                        patched_entry_length(entry.raw, value.replacement_ref_count).ok()?;
                    let prefix = protobuf_length_delimited_prefix_len(patched).ok()?;
                    length.checked_add(prefix)?.checked_add(patched)
                })
                .ok_or_else(DecodeError::invalid)?
        },
        TableDataListEntryMutation::Remove(value) => {
            let entry = stage
                .unique_key(value.key)?
                .ok_or_else(DecodeError::invalid)?;
            source
                .len()
                .checked_sub(entry.end - entry.start)
                .ok_or_else(DecodeError::invalid)?
        },
    };
    let result_fields = source_report
        .fields
        .checked_add(payload_report.fields)
        .and_then(|fields| match mutation {
            TableDataListEntryMutation::Append(_) => fields.checked_add(3),
            TableDataListEntryMutation::RefCount(_) => Some(fields),
            TableDataListEntryMutation::Remove(_) => Some(fields),
        })
        .ok_or_else(DecodeError::invalid)?;
    let result_work = source_report
        .work_bytes
        .checked_add(payload_report.work_bytes)
        .and_then(|work| work.checked_add(source.len()))
        .and_then(|work| work.checked_add(output_bytes.checked_mul(4)?))
        .ok_or_else(DecodeError::invalid)?;
    let result_upper_bound = DecodeResourceUpperBound {
        source_bytes: output_bytes,
        fields: result_fields,
        work_bytes: result_work,
        max_depth: source_report
            .max_depth
            .max(payload_report.max_depth.saturating_add(2)),
        references: source_report
            .references
            .checked_add(payload_report.references)
            .ok_or_else(DecodeError::invalid)?,
        reference_bytes: source_report
            .reference_bytes
            .checked_add(payload_report.reference_bytes)
            .ok_or_else(DecodeError::invalid)?,
        text_bytes: source_report
            .text_bytes
            .checked_add(payload_report.text_bytes)
            .ok_or_else(DecodeError::invalid)?,
    };
    validate_result_ceiling(result_upper_bound, options)?;
    let staging_scratch_bytes = stage
        .entries
        .capacity()
        .checked_mul(size_of::<ListEntryRewriteSpan<'static>>())
        .ok_or_else(DecodeError::invalid)?;
    // `list_entry_insertion_offset` performs one bounded root scan during
    // preparation. A cursor transition performs one additional root scan to
    // stage the exact field span. Charge conservative full-decode ledgers for
    // both scans rather than hiding planning work from the owner.
    let planning_scan_count = if next_list_id_rewrite.is_some() {
        2usize
    } else {
        1usize
    };
    let planning_scan_fields = source_report
        .fields
        .checked_mul(planning_scan_count)
        .ok_or_else(DecodeError::invalid)?;
    let planning_scan_work = source_report
        .work_bytes
        .checked_mul(planning_scan_count)
        .ok_or_else(DecodeError::invalid)?;
    let fields = source_report
        .fields
        .checked_add(payload_report.fields)
        .and_then(|fields| fields.checked_add(planning_scan_fields))
        .and_then(|fields| fields.checked_add(result_upper_bound.fields))
        .and_then(|fields| fields.checked_add(result_upper_bound.fields))
        .ok_or_else(DecodeError::invalid)?;
    let work_bytes = source_report
        .work_bytes
        .checked_add(payload_report.work_bytes)
        .and_then(|work| work.checked_add(planning_scan_work))
        .and_then(|work| work.checked_add(result_upper_bound.work_bytes))
        .and_then(|work| work.checked_add(result_upper_bound.work_bytes))
        .ok_or_else(DecodeError::invalid)?;
    let references = source_report
        .references
        .checked_add(payload_report.references)
        .and_then(|references| references.checked_add(result_upper_bound.references))
        .and_then(|references| references.checked_add(result_upper_bound.references))
        .ok_or_else(DecodeError::invalid)?;
    let scratch_bytes = staging_scratch_bytes;
    let allocations = stage
        .allocation_count
        .checked_add(1)
        .ok_or_else(DecodeError::invalid)?;
    let requirements = TableDataListRewriteRequirements {
        source: source_report,
        result: result_upper_bound,
        output_bytes,
        fields,
        work_bytes,
        max_depth: result_upper_bound.max_depth,
        references,
        scratch_bytes,
        allocations,
        retained_bytes: output_bytes,
    };
    let insertion_at = list_entry_insertion_offset(source, options)?;
    Ok(PreparedTableDataListEntryRewrite {
        source,
        options,
        mutation,
        entries: stage.entries,
        insertion_at,
        next_list_id_rewrite,
        requirements,
    })
}

/// Prepared source-preserving list mutation.  The source remains borrowed
/// until execution, so preparation itself cannot publish or mutate it.
pub struct PreparedTableDataListEntryRewrite<'source> {
    source: &'source [u8],
    options: DecodeOptions,
    mutation: TableDataListEntryMutation<'source>,
    entries: Vec<ListEntryRewriteSpan<'source>>,
    insertion_at: usize,
    next_list_id_rewrite: Option<NextListIdRewriteSpan>,
    requirements: TableDataListRewriteRequirements,
}

impl fmt::Debug for PreparedTableDataListEntryRewrite<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("PreparedTableDataListEntryRewrite")
            .field("requirements", &self.requirements)
            .field("mutation", &self.mutation)
            .field("entries", &self.entries.len())
            .finish()
    }
}

impl PreparedTableDataListEntryRewrite<'_> {
    #[must_use]
    pub const fn requirements(&self) -> TableDataListRewriteRequirements {
        self.requirements
    }

    #[must_use]
    pub const fn prepare_report(&self) -> DecodeReport {
        self.requirements.source
    }

    /// Execute with exact caller-provided ceilings.  The candidate output is
    /// reserved only after every requirement has been checked, then decoded
    /// and verified before being returned to the owner.
    pub fn execute(
        self,
        limits: TableDataListRewriteExecutionLimits,
    ) -> Result<(Vec<u8>, TableDataListRewriteReport), DecodeError> {
        let requirements = self.requirements;
        enforce_table_data_list_execution_limits(requirements, limits)?;
        let mut output = Vec::new();
        reserve_exact(&mut output, requirements.output_bytes)?;
        assemble_table_data_list_entry_rewrite(
            &mut output,
            self.source,
            &self.entries,
            self.insertion_at,
            self.next_list_id_rewrite,
            self.mutation,
        )?;
        if output.len() != requirements.output_bytes {
            return Err(DecodeError::invalid());
        }
        let options = self.options;
        let (snapshot, result) = decode_table_data_list_with_report(&output, options)?;
        if let Some(rewrite) = self.next_list_id_rewrite {
            if snapshot.next_list_id != rewrite.replacement {
                return Err(DecodeError::invalid());
            }
        }
        let mut verifier = ListMutationVerifier {
            mutation: self.mutation,
            matched: matches!(self.mutation, TableDataListEntryMutation::Remove(_)),
        };
        let (_snapshot, verification) =
            decode_table_data_list_with_visitor(&output, options, &mut verifier)?;
        if !verifier.matched {
            return Err(DecodeError::invalid());
        }
        Ok((
            output,
            TableDataListRewriteReport {
                source: requirements.source,
                result,
                verification,
                output_bytes: requirements.output_bytes,
                fields: requirements.fields,
                work_bytes: requirements.work_bytes,
                references: requirements.references,
                scratch_bytes: requirements.scratch_bytes,
                allocations: requirements.allocations,
                retained_bytes: requirements.retained_bytes,
            },
        ))
    }
}

/// One-shot convenience wrapper around the prepared list rewrite.
pub fn rewrite_table_data_list_entry(
    source: &[u8],
    mutation: TableDataListEntryMutation<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, TableDataListRewriteReport), DecodeError> {
    let plan = prepare_table_data_list_entry_rewrite(source, mutation, options)?;
    let limits = plan.requirements().exact_limits();
    plan.execute(limits)
}

struct ListEntryRewriteSpan<'source> {
    start: usize,
    end: usize,
    raw: &'source [u8],
    snapshot: TableDataListEntrySnapshot<'source>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct NextListIdRewriteSpan {
    start: usize,
    end: usize,
    replacement: u32,
}

struct ListEntryRewriteStage<'source> {
    source: &'source [u8],
    options: DecodeOptions,
    source_start: *const u8,
    source_len: usize,
    entries: Vec<ListEntryRewriteSpan<'source>>,
    allocation_count: usize,
}

impl<'source> ListEntryRewriteStage<'source> {
    fn new(source: &'source [u8], options: DecodeOptions) -> Self {
        Self {
            source,
            options,
            source_start: source.as_ptr(),
            source_len: source.len(),
            entries: Vec::new(),
            allocation_count: 0,
        }
    }

    fn has_key(&self, key: u32) -> bool {
        self.entries.iter().any(|entry| entry.snapshot.key() == key)
    }

    fn unique_key(&self, key: u32) -> Result<Option<&ListEntryRewriteSpan<'_>>, DecodeError> {
        let mut selected = None;
        for entry in &self.entries {
            if entry.snapshot.key() == key {
                if selected.is_some() {
                    return Err(DecodeError::invalid());
                }
                selected = Some(entry);
            }
        }
        Ok(selected)
    }
}

impl<'source> StorageVisitor for ListEntryRewriteStage<'source> {
    fn visit_list_entry_record(
        &mut self,
        record: TableDataListEntryRecord<'_>,
    ) -> Result<(), DecodeError> {
        let payload_start = (record.raw().as_ptr() as usize)
            .checked_sub(self.source_start as usize)
            .ok_or_else(DecodeError::invalid)?;
        let raw_len = record.raw().len();
        if raw_len == 0 {
            return Err(DecodeError::invalid());
        }
        let prefix = protobuf_length_delimited_prefix_len(raw_len)?;
        let start = payload_start
            .checked_sub(prefix)
            .ok_or_else(DecodeError::invalid)?;
        let end = payload_start
            .checked_add(raw_len)
            .filter(|end| *end <= self.source_len)
            .ok_or_else(DecodeError::invalid)?;
        let raw = &self.source[payload_start..end];
        let mut budget = Budget::new(raw, self.options)?;
        let snapshot = decode_table_data_list_entry_in(raw, &mut budget, 2)?;
        let capacity = self.entries.capacity();
        self.entries
            .try_reserve(1)
            .map_err(|_| DecodeError::allocation(1))?;
        if self.entries.capacity() != capacity {
            self.allocation_count = self
                .allocation_count
                .checked_add(1)
                .ok_or_else(DecodeError::invalid)?;
        }
        self.entries.push(ListEntryRewriteSpan {
            start,
            end,
            raw,
            snapshot,
        });
        Ok(())
    }
}

fn validate_new_entry_payload(
    payload: TableDataListEntryPayload<'_>,
    options: DecodeOptions,
) -> Result<DecodeReport, DecodeError> {
    match payload {
        TableDataListEntryPayload::String(value) => {
            let mut budget = Budget::new(value.as_bytes(), options)?;
            strict_utf8(value.as_bytes(), &mut budget)?;
            Ok(budget.report())
        },
        TableDataListEntryPayload::Format(value) => {
            let mut budget = Budget::new(value, options)?;
            scan_opaque_message(value, &mut budget, 2)?;
            Ok(budget.report())
        },
        TableDataListEntryPayload::ControlCellSpec(value) => {
            // The control codec is a leaf dependency of this storage seam; it
            // does not import storage, so validating a CellSpecArchive here
            // does not create a module cycle. Keep every supported control
            // strict rather than treating selected CellSpec bytes as opaque.
            let control_options = crate::table::cells::control::DecodeOptions::new(
                options.max_message_bytes,
                options.max_message_bytes,
                options.max_fields,
                options.max_work_bytes,
                options.recursion_limit,
                options.max_references,
                options.max_references.max(1),
                options.max_text_bytes,
            );
            let (_, report) = crate::table::cells::control::decode_any_cell_spec_with_report(
                value,
                control_options,
            )
            .map_err(map_control_codec_error)?;
            Ok(DecodeReport {
                source_bytes: report.input_bytes(),
                fields: report.fields(),
                work_bytes: report.work_bytes(),
                max_depth: report.max_depth(),
                references: report.references(),
                reference_bytes: 0,
                text_bytes: report.text_bytes(),
            })
        },
    }
}

/// Preserve the neutral CellSpec codec's typed resource failures while
/// validating a payload staged through the generic table-storage writer.
///
/// The storage seam predates the control codec and has a deliberately smaller
/// limit vocabulary.  Bytes covers both ingress and candidate-output bounds;
/// the storage reference ceiling is also the neutral dispatcher ceiling for
/// popup item counts (the dispatcher derives `max_items` from it).  Scratch is
/// a fallible staging allocation, so it maps to the storage allocation axis.
/// Other control failures remain invalid wire/source errors rather than being
/// silently converted into a successful opaque payload.
fn map_control_codec_error(error: crate::table::cells::control::DecodeError) -> DecodeError {
    match error.resource_limit() {
        Some(crate::table::cells::control::DecodeLimit::InputBytes { observed, maximum })
        | Some(crate::table::cells::control::DecodeLimit::OutputBytes { observed, maximum }) => {
            DecodeError::limited(DecodeLimit::Bytes { observed, maximum })
        },
        Some(crate::table::cells::control::DecodeLimit::Fields { observed, maximum }) => {
            DecodeError::limited(DecodeLimit::Fields { observed, maximum })
        },
        Some(crate::table::cells::control::DecodeLimit::Work { observed, maximum }) => {
            DecodeError::limited(DecodeLimit::Work { observed, maximum })
        },
        Some(crate::table::cells::control::DecodeLimit::Nesting { observed, maximum }) => {
            DecodeError::limited(DecodeLimit::Nesting { observed, maximum })
        },
        Some(crate::table::cells::control::DecodeLimit::References { observed, maximum })
        | Some(crate::table::cells::control::DecodeLimit::Items { observed, maximum }) => {
            DecodeError::limited(DecodeLimit::References { observed, maximum })
        },
        Some(crate::table::cells::control::DecodeLimit::Text { observed, maximum }) => {
            DecodeError::limited(DecodeLimit::Text { observed, maximum })
        },
        Some(crate::table::cells::control::DecodeLimit::Allocation { requested })
        | Some(crate::table::cells::control::DecodeLimit::Scratch {
            observed: requested,
            ..
        }) => DecodeError::limited(DecodeLimit::Allocation { requested }),
        Some(crate::table::cells::control::DecodeLimit::Retained { observed, maximum }) => {
            DecodeError::limited(DecodeLimit::Retained { observed, maximum })
        },
        None => DecodeError::invalid(),
    }
}

fn entry_matches_payload(
    entry: TableDataListEntrySnapshot<'_>,
    payload: TableDataListEntryPayload<'_>,
) -> bool {
    match payload {
        TableDataListEntryPayload::String(value) => {
            entry.string_value() == Some(value)
                && entry.reference().is_none()
                && entry.formula().is_none()
                && entry.format().is_none()
                && entry.custom_format().is_none()
                && entry.rich_text_payload().is_none()
                && entry.comment_storage().is_none()
                && entry.import_warning_set().is_none()
                && entry.cell_spec().is_none()
        },
        TableDataListEntryPayload::Format(value) => {
            entry.format() == Some(value)
                && entry.string_value().is_none()
                && entry.reference().is_none()
                && entry.formula().is_none()
                && entry.custom_format().is_none()
                && entry.rich_text_payload().is_none()
                && entry.comment_storage().is_none()
                && entry.import_warning_set().is_none()
                && entry.cell_spec().is_none()
        },
        TableDataListEntryPayload::ControlCellSpec(value) => {
            entry.cell_spec() == Some(value)
                && entry.string_value().is_none()
                && entry.reference().is_none()
                && entry.formula().is_none()
                && entry.format().is_none()
                && entry.custom_format().is_none()
                && entry.rich_text_payload().is_none()
                && entry.comment_storage().is_none()
                && entry.import_warning_set().is_none()
        },
    }
}

pub(super) fn append_length_delimited_field_length(
    field: u32,
    payload_len: usize,
) -> Result<usize, DecodeError> {
    let field_len = encoded_varint_len((u64::from(field) << 3) | 2);
    field_len
        .checked_add(encoded_varint_len(
            u64::try_from(payload_len).map_err(|_| DecodeError::invalid())?,
        ))
        .and_then(|length| length.checked_add(payload_len))
        .ok_or_else(DecodeError::invalid)
}

fn encoded_list_entry_length(append: TableDataListEntryAppend<'_>) -> Result<usize, DecodeError> {
    let inner_length = encoded_list_entry_inner_length(append)?;
    append_length_delimited_field_length(3, inner_length)
}

fn encoded_list_entry_inner_length(
    append: TableDataListEntryAppend<'_>,
) -> Result<usize, DecodeError> {
    let mut length = encoded_varint_len(8)
        .checked_add(encoded_varint_len(u64::from(append.key)))
        .and_then(|length| {
            length
                .checked_add(encoded_varint_len(16))
                .and_then(|length| {
                    length.checked_add(encoded_varint_len(u64::from(append.ref_count)))
                })
        })
        .ok_or_else(DecodeError::invalid)?;
    let (field, payload_len) = match append.payload {
        TableDataListEntryPayload::String(value) => (3, value.len()),
        TableDataListEntryPayload::Format(value) => (6, value.len()),
        TableDataListEntryPayload::ControlCellSpec(value) => (12, value.len()),
    };
    length = length
        .checked_add(append_length_delimited_field_length(field, payload_len)?)
        .ok_or_else(DecodeError::invalid)?;
    Ok(length)
}

fn patched_entry_length(raw: &[u8], replacement: u32) -> Result<usize, DecodeError> {
    let (start, end) = wire_field_span(raw, 2)?.ok_or_else(DecodeError::invalid)?;
    let replacement_len = encoded_varint_len(16)
        .checked_add(encoded_varint_len(u64::from(replacement)))
        .ok_or_else(DecodeError::invalid)?;
    raw.len()
        .checked_sub(end - start)
        .and_then(|length| length.checked_add(replacement_len))
        .ok_or_else(DecodeError::invalid)
}

pub(super) fn wire_field_span(
    source: &[u8],
    wanted: u32,
) -> Result<Option<(usize, usize)>, DecodeError> {
    let mut budget = Budget::new(
        source,
        DecodeOptions::new(
            source.len().max(1),
            usize::MAX,
            usize::MAX,
            MAX_RECURSION,
            usize::MAX,
            usize::MAX,
        ),
    )?;
    let mut remaining = source;
    let mut selected = None;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let field = next_field(&mut remaining, &mut budget, 1)?.ok_or_else(DecodeError::invalid)?;
        let end = source.len() - remaining.len();
        if field.number == wanted {
            if selected.is_some() {
                return Err(DecodeError::invalid());
            }
            selected = Some((start, end));
        }
    }
    Ok(selected)
}

fn list_entry_insertion_offset(
    source: &[u8],
    options: DecodeOptions,
) -> Result<usize, DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let mut remaining = source;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let field = next_field(&mut remaining, &mut budget, 1)?.ok_or_else(DecodeError::invalid)?;
        if field.number == 4 {
            return Ok(start);
        }
    }
    Ok(source.len())
}

fn append_table_data_list_entry(
    output: &mut Vec<u8>,
    append: TableDataListEntryAppend<'_>,
) -> Result<(), DecodeError> {
    let (field, payload) = match append.payload {
        TableDataListEntryPayload::String(value) => (3, value.as_bytes()),
        TableDataListEntryPayload::Format(value) => (6, value),
        TableDataListEntryPayload::ControlCellSpec(value) => (12, value),
    };
    let inner_length = encoded_list_entry_inner_length(append)?;
    encode_key(output, 3, 2);
    encode_varint(
        output,
        u64::try_from(inner_length).map_err(|_| DecodeError::invalid())?,
    );
    encode_key(output, 1, 0);
    encode_varint(output, u64::from(append.key));
    encode_key(output, 2, 0);
    encode_varint(output, u64::from(append.ref_count));
    encode_key(output, field, 2);
    encode_varint(
        output,
        u64::try_from(payload.len()).map_err(|_| DecodeError::invalid())?,
    );
    output.extend_from_slice(payload);
    Ok(())
}

fn patch_table_data_list_entry_refcount(
    output: &mut Vec<u8>,
    raw: &[u8],
    replacement: u32,
) -> Result<(), DecodeError> {
    let (start, end) = wire_field_span(raw, 2)?.ok_or_else(DecodeError::invalid)?;
    output.extend_from_slice(&raw[..start]);
    encode_key(output, 2, 0);
    encode_varint(output, u64::from(replacement));
    output.extend_from_slice(&raw[end..]);
    Ok(())
}

fn assemble_table_data_list_entry_rewrite(
    output: &mut Vec<u8>,
    source: &[u8],
    entries: &[ListEntryRewriteSpan<'_>],
    insertion_at: usize,
    next_list_id_rewrite: Option<NextListIdRewriteSpan>,
    mutation: TableDataListEntryMutation<'_>,
) -> Result<(), DecodeError> {
    let mut cursor = 0usize;
    let mut next_list_id_rewritten = false;
    if let TableDataListEntryMutation::Append(append) = mutation {
        append_source_span(
            output,
            source,
            0,
            insertion_at,
            next_list_id_rewrite,
            &mut next_list_id_rewritten,
        )?;
        append_table_data_list_entry(output, append)?;
        cursor = insertion_at;
    }
    for entry in entries {
        if entry.start < cursor {
            continue;
        }
        append_source_span(
            output,
            source,
            cursor,
            entry.start,
            next_list_id_rewrite,
            &mut next_list_id_rewritten,
        )?;
        let selected = match mutation {
            TableDataListEntryMutation::RefCount(edit) => entry.snapshot.key() == edit.key,
            TableDataListEntryMutation::Remove(edit) => entry.snapshot.key() == edit.key,
            TableDataListEntryMutation::Append(_) => false,
        };
        match mutation {
            TableDataListEntryMutation::Remove(_) if selected => {},
            TableDataListEntryMutation::RefCount(edit) if selected => {
                encode_key(output, 3, 2);
                let patched_len = patched_entry_length(entry.raw, edit.replacement_ref_count)?;
                encode_varint(
                    output,
                    u64::try_from(patched_len).map_err(|_| DecodeError::invalid())?,
                );
                patch_table_data_list_entry_refcount(
                    output,
                    entry.raw,
                    edit.replacement_ref_count,
                )?;
            },
            _ => output.extend_from_slice(&source[entry.start..entry.end]),
        }
        cursor = entry.end;
    }
    append_source_span(
        output,
        source,
        cursor,
        source.len(),
        next_list_id_rewrite,
        &mut next_list_id_rewritten,
    )?;
    if next_list_id_rewrite.is_some() != next_list_id_rewritten {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn append_source_span(
    output: &mut Vec<u8>,
    source: &[u8],
    start: usize,
    end: usize,
    next_list_id_rewrite: Option<NextListIdRewriteSpan>,
    rewritten: &mut bool,
) -> Result<(), DecodeError> {
    if start > end || end > source.len() {
        return Err(DecodeError::invalid());
    }
    let Some(rewrite) = next_list_id_rewrite else {
        output.extend_from_slice(&source[start..end]);
        return Ok(());
    };
    let overlaps = rewrite.start < end && start < rewrite.end;
    if !overlaps {
        output.extend_from_slice(&source[start..end]);
        return Ok(());
    }
    if *rewritten || rewrite.start < start || rewrite.end > end || rewrite.start >= rewrite.end {
        return Err(DecodeError::invalid());
    }
    output.extend_from_slice(&source[start..rewrite.start]);
    encode_key(output, 2, 0);
    encode_varint(output, u64::from(rewrite.replacement));
    output.extend_from_slice(&source[rewrite.end..end]);
    *rewritten = true;
    Ok(())
}

fn enforce_table_data_list_execution_limits(
    requirements: TableDataListRewriteRequirements,
    limits: TableDataListRewriteExecutionLimits,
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
        return Err(DecodeError::limited(DecodeLimit::Allocation {
            requested: requirements.scratch_bytes,
        }));
    }
    if requirements.allocations > limits.allocations {
        return Err(DecodeError::limited(DecodeLimit::Allocation {
            requested: requirements.allocations,
        }));
    }
    if requirements.retained_bytes > limits.retained_bytes {
        return Err(DecodeError::limited(DecodeLimit::Retained {
            observed: requirements.retained_bytes,
            maximum: limits.retained_bytes,
        }));
    }
    Ok(())
}

struct ListMutationVerifier<'source> {
    mutation: TableDataListEntryMutation<'source>,
    matched: bool,
}

impl StorageVisitor for ListMutationVerifier<'_> {
    fn visit_list_entry(
        &mut self,
        entry: TableDataListEntrySnapshot<'_>,
    ) -> Result<(), DecodeError> {
        match self.mutation {
            TableDataListEntryMutation::Append(append) if entry.key() == append.key => {
                if self.matched
                    || entry.ref_count() != append.ref_count
                    || !entry_matches_payload(entry, append.payload)
                {
                    return Err(DecodeError::invalid());
                }
                self.matched = true;
            },
            TableDataListEntryMutation::RefCount(edit) if entry.key() == edit.key => {
                if self.matched || entry.ref_count() != edit.replacement_ref_count {
                    return Err(DecodeError::invalid());
                }
                self.matched = true;
            },
            TableDataListEntryMutation::Remove(remove) if entry.key() == remove.key => {
                self.matched = false;
                return Err(DecodeError::invalid());
            },
            _ => {},
        }
        Ok(())
    }
}
