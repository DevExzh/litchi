use core::mem::size_of;
use core::num::NonZeroU64;
use litchi_iwa_protos::buffa_package_metadata_media_generated::LitchiIwaPackageMetadataMediaProjection as projection;

use super::{
    DATA_METADATA_MAP_ENTRY_DATA_FIELD, DATA_METADATA_MAP_ENTRY_FIELD,
    DATA_METADATA_MAP_ENTRY_METADATA_FIELD, DecodeError, DecodeLimit, DecodeOptions, DecodeReport,
    InvalidReason, ScanState, bytes, fields, finish_u64_identities, next_field,
    parse_reference_facts, varint,
};

/// Strict borrowed witness for the external `TSP.DataMetadataMap` payload
/// referenced by PackageMetadata field 10.
///
/// PackageMetadata stores only a local reference to this object.  The object
/// payload therefore has to be supplied by the package/archive owner.  The
/// constructor validates the complete payload and records finite scan facts;
/// callers cannot provide a precomputed membership boolean.  Preparation
/// still compares [`Self::object_identifier`] with the source root edge and
/// rechecks every selected DataInfo identifier against this payload.
///
/// The package owner must resolve the current type-11015 object from the
/// same immutable package source and verify its root edge and component.
/// This witness validates the supplied wire content, not archive provenance.
/// Before reclaiming archive objects or ZIP members, the owner must also
/// check physical data references outside PackageMetadata; this codec only
/// authorizes changes to the supplied metadata records.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataMetadataMapSource<'source> {
    object_identifier: u64,
    payload: &'source [u8],
    fields: usize,
    work_bytes: usize,
    entries: usize,
    unknown_fields: bool,
    max_depth: u32,
    scratch_bytes: usize,
    allocations: usize,
}

impl<'source> DataMetadataMapSource<'source> {
    /// Validate one source `DataMetadataMap` payload for use as a removal
    /// witness.  The package/archive owner must resolve the PackageMetadata
    /// root reference to the unique current object and its native
    /// `DataMetadataMap` message before calling this constructor; this neutral
    /// codec can validate the borrowed payload and pair its identifier with
    /// the root edge, but cannot prove archive provenance from bytes alone.
    /// The payload remains borrowed and is never rewritten.
    pub fn from_source(
        object_identifier: u64,
        payload: &'source [u8],
        options: DecodeOptions,
    ) -> Result<Self, DecodeError> {
        if NonZeroU64::new(object_identifier).is_none() {
            return Err(DecodeError::invalid(InvalidReason::InvalidIdentifier));
        }
        let report = scan_data_metadata_map(payload, options)?;
        Ok(Self {
            object_identifier,
            payload,
            fields: report.fields,
            work_bytes: report.work_bytes,
            entries: report.entries,
            unknown_fields: report.unknown_fields,
            max_depth: report.max_depth,
            scratch_bytes: report.scratch_bytes,
            allocations: report.allocations,
        })
    }

    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }

    /// Borrow the exact source map payload used for validation.
    #[must_use]
    pub const fn payload(self) -> &'source [u8] {
        self.payload
    }

    /// Number of validated map wire fields in the witness scan.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Work consumed by one complete witness validation scan, including the
    /// bounded duplicate-key audit.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    #[must_use]
    pub const fn entries(self) -> usize {
        self.entries
    }

    /// Whether the validated map contains extension fields outside its
    /// selected schema envelope.  Format owners may still inspect such a map
    /// through the visitor; DataInfo removal treats it as ambiguous.
    #[must_use]
    pub const fn has_unknown_fields(self) -> bool {
        self.unknown_fields
    }

    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Temporary bytes required by the bounded duplicate-key audit.  The
    /// witness itself retains no parsed map collection.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// The constructor uses one temporary key vector, which is released
    /// before the witness is returned.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Visit each validated map key/reference pair without retaining a
    /// collection.  This is the neutral borrowed seam for format owners that
    /// need the map closure while retaining their own archive-object checks.
    pub fn visit_entries(
        self,
        options: DecodeOptions,
        visitor: &mut dyn DataMetadataMapVisitor,
    ) -> Result<DecodeReport, DecodeError> {
        visit_data_metadata_map(self.payload, options, visitor)
    }

    /// Check map membership from the validated payload.  The lookup reparses
    /// only the borrowed key envelopes and is finite in the payload length;
    /// callers that perform several lookups should charge one lookup pass per
    /// selected identifier.
    pub fn contains_data_identifier(
        self,
        identifier: u64,
        options: DecodeOptions,
    ) -> Result<bool, DecodeError> {
        if NonZeroU64::new(identifier).is_none() {
            return Err(DecodeError::invalid(InvalidReason::InvalidIdentifier));
        }
        data_metadata_map_contains(self.payload, identifier, options)
    }

    /// Conservative work charged for one membership lookup pass.
    #[must_use]
    pub const fn lookup_work_bytes(self) -> usize {
        if self.payload.is_empty() {
            1
        } else {
            self.payload.len().saturating_mul(2)
        }
    }
}

/// One validated borrowed DataMetadataMap entry.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataMetadataMapEntry {
    data_identifier: u64,
    metadata_object_identifier: u64,
    unknown_fields: bool,
}

impl DataMetadataMapEntry {
    #[must_use]
    pub const fn data_identifier(self) -> u64 {
        self.data_identifier
    }

    #[must_use]
    pub const fn metadata_object_identifier(self) -> u64 {
        self.metadata_object_identifier
    }

    #[must_use]
    pub const fn has_unknown_fields(self) -> bool {
        self.unknown_fields
    }
}

/// Visitor used by [`DataMetadataMapSource::visit_entries`].
pub trait DataMetadataMapVisitor {
    fn visit_entry(&mut self, _entry: DataMetadataMapEntry) -> Result<(), DecodeError> {
        Ok(())
    }
}

#[derive(Debug, Clone, Copy)]
struct DataMetadataMapReport {
    fields: usize,
    work_bytes: usize,
    entries: usize,
    unknown_fields: bool,
    max_depth: u32,
    scratch_bytes: usize,
    allocations: usize,
}

#[derive(Debug, Clone, Copy)]
struct DataMetadataMapEntryFacts {
    entry: DataMetadataMapEntry,
    unknown_fields: bool,
}

fn parse_data_metadata_map_entry(
    payload: &[u8],
    options: DecodeOptions,
    state: &mut ScanState,
) -> Result<DataMetadataMapEntryFacts, DecodeError> {
    if payload.len() > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: payload.len(),
            maximum: options.max_message_bytes,
        }));
    }
    state.work(payload.len(), options)?;
    let mut data_identifier = None;
    let mut metadata_object_identifier = None;
    let mut deprecated_type = None;
    let mut external = None;
    let mut unknown_fields = false;
    for result in fields(payload) {
        let field = result?;
        state.field(field, options, 2)?;
        match field.number {
            DATA_METADATA_MAP_ENTRY_DATA_FIELD => {
                if data_identifier.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = varint(payload, field)?;
                if NonZeroU64::new(value).is_none() {
                    return Err(DecodeError::invalid(InvalidReason::InvalidIdentifier));
                }
                data_identifier = Some(value);
            },
            DATA_METADATA_MAP_ENTRY_METADATA_FIELD => {
                if metadata_object_identifier.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let reference = parse_reference_facts(bytes(payload, field)?, options, state, 3)?;
                if reference.external == Some(true) {
                    return Err(DecodeError::invalid(InvalidReason::UnsupportedField));
                }
                unknown_fields |= reference.unknown_fields;
                deprecated_type = reference.deprecated_type;
                external = reference.external;
                metadata_object_identifier = Some(reference.identifier);
            },
            _ => {
                unknown_fields = true;
                state.unknown()?;
            },
        }
    }
    let view: projection::DataMetadataMapEntryArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(payload)
        .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_data_identifier() || view.data_identifier != data_identifier.unwrap_or_default() {
        return Err(DecodeError::invalid(InvalidReason::Verification));
    }
    let metadata = view
        .data_metadata
        .get()
        .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?
        .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?;
    if !metadata.has_identifier()
        || metadata.identifier != metadata_object_identifier.unwrap_or_default()
        || metadata.deprecated_type != deprecated_type
        || metadata.deprecated_is_external != external
    {
        return Err(DecodeError::invalid(InvalidReason::Verification));
    }
    Ok(DataMetadataMapEntryFacts {
        entry: DataMetadataMapEntry {
            data_identifier: data_identifier
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
            metadata_object_identifier: metadata_object_identifier
                .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
            unknown_fields,
        },
        unknown_fields,
    })
}

fn map_entry_identifier(
    payload: &[u8],
    options: DecodeOptions,
    state: &mut ScanState,
) -> Result<u64, DecodeError> {
    let mut identifier = None;
    for result in fields(payload) {
        let field = result?;
        state.field(field, options, 2)?;
        if field.number != DATA_METADATA_MAP_ENTRY_DATA_FIELD {
            continue;
        }
        if identifier.is_some() {
            return Err(DecodeError::invalid(InvalidReason::DuplicateField));
        }
        let value = varint(payload, field)?;
        if NonZeroU64::new(value).is_none() {
            return Err(DecodeError::invalid(InvalidReason::InvalidIdentifier));
        }
        identifier = Some(value);
    }
    identifier.ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))
}

fn scan_data_metadata_map_pass(
    payload: &[u8],
    options: DecodeOptions,
    state: &mut ScanState,
    mut identifiers: Option<&mut Vec<u64>>,
) -> Result<(usize, bool), DecodeError> {
    let mut entries = 0usize;
    let mut unknown_fields = false;
    let mut offset = 0usize;
    while let Some(field) = next_field(payload, offset)? {
        offset = field.end;
        state.field(field, options, 1)?;
        if field.number != DATA_METADATA_MAP_ENTRY_FIELD {
            unknown_fields = true;
            state.unknown()?;
            continue;
        }
        entries = entries
            .checked_add(1)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
        if entries > options.max_data_records {
            return Err(DecodeError::limited(DecodeLimit::DataRecords {
                observed: entries,
                maximum: options.max_data_records,
            }));
        }
        let entry_payload = bytes(payload, field)?;
        let entry = parse_data_metadata_map_entry(entry_payload, options, state)?;
        if let Some(identifiers) = identifiers.as_deref_mut() {
            identifiers.push(entry.entry.data_identifier);
        }
        unknown_fields |= entry.unknown_fields;
    }
    Ok((entries, unknown_fields))
}

fn scan_data_metadata_map(
    payload: &[u8],
    options: DecodeOptions,
) -> Result<DataMetadataMapReport, DecodeError> {
    let mut state = ScanState::new(payload, options)?;
    // First validate and count all entries without allocating.  The second
    // pass can then reserve exactly one key vector, making the scratch and
    // allocation ledger deterministic for the duplicate sort.
    let (entries, first_unknown_fields) =
        scan_data_metadata_map_pass(payload, options, &mut state, None)?;
    let scratch_bytes = entries.saturating_mul(size_of::<u64>());
    let mut identifiers = Vec::new();
    if entries != 0 {
        state.work(scratch_bytes, options)?;
        identifiers.try_reserve_exact(entries).map_err(|_error| {
            DecodeError::limited(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    }
    let (second_entries, second_unknown_fields) =
        scan_data_metadata_map_pass(payload, options, &mut state, Some(&mut identifiers))?;
    if second_entries != entries {
        return Err(DecodeError::invalid(InvalidReason::Verification));
    }
    finish_u64_identities(
        &mut identifiers,
        InvalidReason::DuplicateDataInfo,
        options,
        &mut state,
    )?;
    let report = state.report();
    Ok(DataMetadataMapReport {
        fields: report.fields,
        work_bytes: report.work_bytes,
        entries,
        unknown_fields: first_unknown_fields || second_unknown_fields,
        max_depth: report.max_depth,
        scratch_bytes,
        allocations: if entries == 0 { 0 } else { 1 },
    })
}

fn data_metadata_map_contains(
    payload: &[u8],
    identifier: u64,
    options: DecodeOptions,
) -> Result<bool, DecodeError> {
    let mut state = ScanState::new(payload, options)?;
    let mut offset = 0usize;
    while let Some(field) = next_field(payload, offset)? {
        offset = field.end;
        state.field(field, options, 1)?;
        if field.number != DATA_METADATA_MAP_ENTRY_FIELD {
            continue;
        }
        state.data_record(options)?;
        if map_entry_identifier(bytes(payload, field)?, options, &mut state)? == identifier {
            return Ok(true);
        }
    }
    Ok(false)
}

fn visit_data_metadata_map(
    payload: &[u8],
    options: DecodeOptions,
    visitor: &mut dyn DataMetadataMapVisitor,
) -> Result<DecodeReport, DecodeError> {
    let mut state = ScanState::new(payload, options)?;
    let mut offset = 0usize;
    while let Some(field) = next_field(payload, offset)? {
        offset = field.end;
        state.field(field, options, 1)?;
        if field.number != DATA_METADATA_MAP_ENTRY_FIELD {
            state.unknown()?;
            continue;
        }
        state.data_record(options)?;
        state.data_reference()?;
        let facts = parse_data_metadata_map_entry(bytes(payload, field)?, options, &mut state)?;
        visitor.visit_entry(facts.entry)?;
    }
    Ok(state.report())
}
