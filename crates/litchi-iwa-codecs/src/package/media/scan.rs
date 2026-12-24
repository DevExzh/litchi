use core::num::NonZeroU64;

use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, InvalidReason, MAX_RECURSION,
    PackageMetadataMediaVisitor, ROOT_COMPONENT_FIELD, ROOT_DATA_INFO_FIELD,
    ROOT_DATA_METADATA_MAP_FIELD, ROOT_LAST_IDENTIFIER_FIELD, ROOT_SAVE_TOKEN_FIELD,
    ROOT_VERSIONED_COMPONENT_FIELD, WireField, bytes, next_field, parse_component, parse_data_info,
    parse_reference_facts, validate_packed_varints, validate_unique_records, varint,
};

/// Scan the metadata closure while streaming records to `visitor`.
pub fn visit_package_metadata_media(
    source: &[u8],
    options: DecodeOptions,
    visitor: &mut dyn PackageMetadataMediaVisitor,
) -> Result<DecodeReport, DecodeError> {
    scan(source, options, visitor)
}

/// Scan without retaining any record and return exact topology facts.
pub fn inspect_package_metadata_media(
    source: &[u8],
    options: DecodeOptions,
) -> Result<DecodeReport, DecodeError> {
    let mut visitor = NoopVisitor;
    scan(source, options, &mut visitor)
}

pub(super) struct NoopVisitor;

impl PackageMetadataMediaVisitor for NoopVisitor {}

#[derive(Debug, Clone, Copy)]
pub(super) struct ScanState {
    input_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    pub(super) max_locator_bytes: usize,
    components: usize,
    data_records: usize,
    data_references: usize,
    owners: usize,
    unknown_records: usize,
    data_metadata_map_present: bool,
    data_metadata_map_identifier: Option<u64>,
    data_metadata_map_unknown_fields: bool,
}

impl ScanState {
    pub(super) fn new(source: &[u8], options: DecodeOptions) -> Result<Self, DecodeError> {
        if source.len() > options.max_message_bytes {
            return Err(DecodeError::limited(DecodeLimit::Bytes {
                observed: source.len(),
                maximum: options.max_message_bytes,
            }));
        }
        if options.max_depth == 0 || options.max_depth > MAX_RECURSION {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: options.max_depth,
                maximum: MAX_RECURSION,
            }));
        }
        Ok(Self {
            input_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            max_locator_bytes: 0,
            components: 0,
            data_records: 0,
            data_references: 0,
            owners: 0,
            unknown_records: 0,
            data_metadata_map_present: false,
            data_metadata_map_identifier: None,
            data_metadata_map_unknown_fields: false,
        })
    }

    pub(super) fn field(
        &mut self,
        field: WireField,
        options: DecodeOptions,
        depth: u32,
    ) -> Result<(), DecodeError> {
        self.fields = self
            .fields
            .checked_add(1)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
        if self.fields > options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed: self.fields,
                maximum: options.max_fields,
            }));
        }
        self.work_bytes = self
            .work_bytes
            .checked_add(field.end.saturating_sub(field.start))
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
        if self.work_bytes > options.max_work_bytes {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed: self.work_bytes,
                maximum: options.max_work_bytes,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        if depth > options.max_depth {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: depth,
                maximum: options.max_depth,
            }));
        }
        Ok(())
    }

    pub(super) fn work(
        &mut self,
        amount: usize,
        options: DecodeOptions,
    ) -> Result<(), DecodeError> {
        self.work_bytes = self
            .work_bytes
            .checked_add(amount)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
        if self.work_bytes > options.max_work_bytes {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed: self.work_bytes,
                maximum: options.max_work_bytes,
            }));
        }
        Ok(())
    }

    fn component(&mut self, options: DecodeOptions) -> Result<(), DecodeError> {
        self.components = self
            .components
            .checked_add(1)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
        if self.components > options.max_components {
            return Err(DecodeError::limited(DecodeLimit::Components {
                observed: self.components,
                maximum: options.max_components,
            }));
        }
        Ok(())
    }

    pub(super) fn data_record(&mut self, options: DecodeOptions) -> Result<(), DecodeError> {
        self.data_records = self
            .data_records
            .checked_add(1)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
        if self.data_records > options.max_data_records {
            return Err(DecodeError::limited(DecodeLimit::DataRecords {
                observed: self.data_records,
                maximum: options.max_data_records,
            }));
        }
        Ok(())
    }

    pub(super) fn data_reference(&mut self) -> Result<(), DecodeError> {
        self.data_references = self
            .data_references
            .checked_add(1)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
        Ok(())
    }

    pub(super) fn owner(&mut self, options: DecodeOptions) -> Result<(), DecodeError> {
        self.owners = self
            .owners
            .checked_add(1)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
        if self.owners > options.max_owners {
            return Err(DecodeError::limited(DecodeLimit::Owners {
                observed: self.owners,
                maximum: options.max_owners,
            }));
        }
        Ok(())
    }

    pub(super) fn unknown(&mut self) -> Result<(), DecodeError> {
        self.unknown_records = self
            .unknown_records
            .checked_add(1)
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
        Ok(())
    }

    pub(super) fn report(self) -> DecodeReport {
        DecodeReport {
            input_bytes: self.input_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            max_locator_bytes: self.max_locator_bytes,
            components: self.components,
            data_records: self.data_records,
            data_references: self.data_references,
            owners: self.owners,
            unknown_records: self.unknown_records,
            data_metadata_map_present: self.data_metadata_map_present,
            data_metadata_map_identifier: self.data_metadata_map_identifier,
            data_metadata_map_unknown_fields: self.data_metadata_map_unknown_fields,
        }
    }
}

fn scan(
    source: &[u8],
    options: DecodeOptions,
    visitor: &mut dyn PackageMetadataMediaVisitor,
) -> Result<DecodeReport, DecodeError> {
    let mut state = ScanState::new(source, options)?;
    validate_unique_records(source, options, &mut state)?;
    let mut last_identifier = None;
    let mut save_token_seen = false;
    let mut offset = 0usize;
    while let Some(field) = next_field(source, offset)? {
        offset = field.end;
        state.field(field, options, 1)?;
        match field.number {
            ROOT_LAST_IDENTIFIER_FIELD => {
                if last_identifier.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let identifier = varint(source, field)?;
                if NonZeroU64::new(identifier).is_none() {
                    return Err(DecodeError::invalid(InvalidReason::InvalidIdentifier));
                }
                last_identifier = Some(identifier);
            },
            ROOT_COMPONENT_FIELD | ROOT_VERSIONED_COMPONENT_FIELD => {
                state.component(options)?;
                parse_component(
                    source,
                    field.payload(source),
                    options,
                    &mut state,
                    field.number == ROOT_VERSIONED_COMPONENT_FIELD,
                    visitor,
                )?;
            },
            ROOT_DATA_INFO_FIELD => {
                state.data_record(options)?;
                parse_data_info(source, field.payload(source), options, &mut state, visitor)?;
            },
            ROOT_SAVE_TOKEN_FIELD => {
                if save_token_seen {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let _ = varint(source, field)?;
                save_token_seen = true;
            },
            ROOT_DATA_METADATA_MAP_FIELD => {
                if state.data_metadata_map_present {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let payload = bytes(source, field)?;
                let reference = parse_reference_facts(payload, options, &mut state, 2)?;
                state.data_metadata_map_present = true;
                state.data_metadata_map_identifier = Some(reference.identifier);
                state.data_metadata_map_unknown_fields = reference.unknown_fields;
            },
            2 => {
                let _ = bytes(source, field)?;
            },
            5..=7 => {
                validate_packed_varints(bytes(source, field)?)?;
            },
            9 => {
                let value = varint(source, field)?;
                if value > 2 {
                    return Err(DecodeError::invalid(InvalidReason::UnsupportedField));
                }
            },
            _ => {
                // Unknown root fields remain byte-authoritative and are
                // intentionally preserved by the rewriter.
                state.unknown()?;
            },
        }
    }
    if last_identifier.is_none() {
        return Err(DecodeError::invalid(InvalidReason::MissingRequiredField));
    }
    Ok(state.report())
}
