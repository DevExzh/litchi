use super::{
    Budget, COLOR_PRESETS_FIELD, DOCUMENT_STYLESHEET_FIELD, DecodeError, DecodeLimit,
    DecodeOptions, EXTENSION_FIELDS, FieldPatch, LEGACY_STYLESHEET_FIELD, NEW_PRESET_UUIDS_FIELD,
    OLD_PRESET_UUIDS_FIELD, RawFieldScope, THEME_IDENTIFIER_FIELD, THEME_SUPER_FIELD,
    ThemeExtension, ThemeReferenceSnapshot, append_raw_field, encoded_field_len,
    extension_patch_index, field_overflow, is_known_base_or_extension, output_overflow,
    push_varint, read_varint, scan_fields, validate_color, validate_options, validate_reference,
    validate_theme_extension, validate_uuid,
};

/// A requested source-preserving theme mutation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ThemeArchiveWrite<'source> {
    pub(super) legacy: FieldPatch<'source>,
    pub(super) identifier: FieldPatch<'source>,
    pub(super) document: FieldPatch<'source>,
    pub(super) extensions: [FieldPatch<'source>; 5],
}

impl<'source> ThemeArchiveWrite<'source> {
    /// Build a no-op write that preserves every source span exactly.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            legacy: FieldPatch::Preserve,
            identifier: FieldPatch::Preserve,
            document: FieldPatch::Preserve,
            extensions: [FieldPatch::Preserve; 5],
        }
    }

    /// Replace the legacy stylesheet reference payload.
    #[must_use]
    pub const fn with_legacy_stylesheet(mut self, payload: &'source [u8]) -> Self {
        self.legacy = FieldPatch::Replace(payload);
        self
    }

    /// Clear the legacy stylesheet reference.
    #[must_use]
    pub const fn clear_legacy_stylesheet(mut self) -> Self {
        self.legacy = FieldPatch::Clear;
        self
    }

    /// Replace the UTF-8 theme identifier.
    #[must_use]
    pub fn with_theme_identifier(mut self, identifier: &'source str) -> Self {
        self.identifier = FieldPatch::Replace(identifier.as_bytes());
        self
    }

    /// Clear the theme identifier.
    #[must_use]
    pub const fn clear_theme_identifier(mut self) -> Self {
        self.identifier = FieldPatch::Clear;
        self
    }

    /// Replace the document stylesheet reference payload.
    #[must_use]
    pub const fn with_document_stylesheet(mut self, payload: &'source [u8]) -> Self {
        self.document = FieldPatch::Replace(payload);
        self
    }

    /// Clear the document stylesheet reference.
    #[must_use]
    pub const fn clear_document_stylesheet(mut self) -> Self {
        self.document = FieldPatch::Clear;
        self
    }

    /// Replace the TSD drawing preset extension payload.
    #[must_use]
    pub const fn with_drawing_presets(mut self, payload: &'source [u8]) -> Self {
        self.extensions[0] = FieldPatch::Replace(payload);
        self
    }

    /// Clear the TSD drawing preset extension.
    #[must_use]
    pub const fn clear_drawing_presets(mut self) -> Self {
        self.extensions[0] = FieldPatch::Clear;
        self
    }

    /// Replace the TSWP text preset extension payload.
    #[must_use]
    pub const fn with_text_presets(mut self, payload: &'source [u8]) -> Self {
        self.extensions[1] = FieldPatch::Replace(payload);
        self
    }

    /// Clear the TSWP text preset extension.
    #[must_use]
    pub const fn clear_text_presets(mut self) -> Self {
        self.extensions[1] = FieldPatch::Clear;
        self
    }

    /// Replace the TSCH chart preset extension payload.
    #[must_use]
    pub const fn with_chart_presets(mut self, payload: &'source [u8]) -> Self {
        self.extensions[2] = FieldPatch::Replace(payload);
        self
    }

    /// Clear the TSCH chart preset extension.
    #[must_use]
    pub const fn clear_chart_presets(mut self) -> Self {
        self.extensions[2] = FieldPatch::Clear;
        self
    }

    /// Replace the TST table preset extension payload.
    #[must_use]
    pub const fn with_table_presets(mut self, payload: &'source [u8]) -> Self {
        self.extensions[3] = FieldPatch::Replace(payload);
        self
    }

    /// Clear the TST table preset extension.
    #[must_use]
    pub const fn clear_table_presets(mut self) -> Self {
        self.extensions[3] = FieldPatch::Clear;
        self
    }

    /// Replace the TSA application preset extension payload.
    #[must_use]
    pub const fn with_application_presets(mut self, payload: &'source [u8]) -> Self {
        self.extensions[4] = FieldPatch::Replace(payload);
        self
    }

    /// Clear the TSA application preset extension.
    #[must_use]
    pub const fn clear_application_presets(mut self) -> Self {
        self.extensions[4] = FieldPatch::Clear;
        self
    }

    /// Rewrite one repeated TSP.Reference list in an existing extension.
    ///
    /// The rewrite remains part of the complete archive transaction. The
    /// source extension is scanned and the selected list is emitted directly
    /// into the final archive candidate, so no detached replacement buffer is
    /// needed between the extension and wrapper passes.
    #[must_use]
    pub fn with_reference_list(
        mut self,
        extension: ThemeExtension,
        field_number: u32,
        references: &'source [ThemeReferenceSnapshot],
    ) -> Self {
        self.extensions[extension_patch_index(extension)] = FieldPatch::ReferenceList {
            extension,
            field_number,
            references,
        };
        self
    }
}

impl Default for ThemeArchiveWrite<'_> {
    fn default() -> Self {
        Self::new()
    }
}

/// Bounded constructor for a fresh `TSS.ThemeArchive` wrapper.
///
/// Setters accept complete encoded payloads so a focused format package can
/// own the schema-specific preset records while this neutral owner remains
/// responsible for the envelope, repeated UUID/color records, limits, and
/// unknown-field preservation.  `encode` validates every supplied payload
/// before allocating the one candidate buffer.
#[derive(Debug)]
pub struct ThemeArchiveBuilder<'source> {
    legacy: Option<&'source [u8]>,
    identifier: Option<&'source str>,
    document: Option<&'source [u8]>,
    old_uuids: Option<&'source [&'source [u8]]>,
    new_uuids: Option<&'source [&'source [u8]]>,
    colors: Option<&'source [&'source [u8]]>,
    extensions: [Option<&'source [u8]>; 5],
    unknown_wrapper: Option<&'source [&'source [u8]]>,
    unknown_base: Option<&'source [&'source [u8]]>,
}

impl<'source> ThemeArchiveBuilder<'source> {
    /// Build an empty theme archive.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            legacy: None,
            identifier: None,
            document: None,
            old_uuids: None,
            new_uuids: None,
            colors: None,
            extensions: [None; 5],
            unknown_wrapper: None,
            unknown_base: None,
        }
    }

    /// Set the encoded legacy stylesheet `TSP.Reference` payload.
    #[must_use]
    pub const fn with_legacy_stylesheet(mut self, payload: &'source [u8]) -> Self {
        self.legacy = Some(payload);
        self
    }

    /// Set the UTF-8 theme identifier.
    #[must_use]
    pub fn with_theme_identifier(mut self, identifier: &'source str) -> Self {
        self.identifier = Some(identifier);
        self
    }

    /// Set the encoded document stylesheet `TSP.Reference` payload.
    #[must_use]
    pub const fn with_document_stylesheet(mut self, payload: &'source [u8]) -> Self {
        self.document = Some(payload);
        self
    }

    /// Set the borrowed encoded `TSP.UUID` old replacement list.
    #[must_use]
    pub const fn with_old_uuid_payloads(mut self, payloads: &'source [&'source [u8]]) -> Self {
        self.old_uuids = Some(payloads);
        self
    }

    /// Set the borrowed encoded `TSP.UUID` new replacement list.
    #[must_use]
    pub const fn with_new_uuid_payloads(mut self, payloads: &'source [&'source [u8]]) -> Self {
        self.new_uuids = Some(payloads);
        self
    }

    /// Set the borrowed encoded `TSP.Color` preset list.
    #[must_use]
    pub const fn with_color_preset_payloads(mut self, payloads: &'source [&'source [u8]]) -> Self {
        self.colors = Some(payloads);
        self
    }

    /// Set the complete TSD drawing preset extension payload.
    #[must_use]
    pub const fn with_drawing_presets(mut self, payload: &'source [u8]) -> Self {
        self.extensions[0] = Some(payload);
        self
    }

    /// Set the complete TSWP text preset extension payload.
    #[must_use]
    pub const fn with_text_presets(mut self, payload: &'source [u8]) -> Self {
        self.extensions[1] = Some(payload);
        self
    }

    /// Set the complete TSCH chart preset extension payload.
    #[must_use]
    pub const fn with_chart_presets(mut self, payload: &'source [u8]) -> Self {
        self.extensions[2] = Some(payload);
        self
    }

    /// Set the complete TST table preset extension payload.
    #[must_use]
    pub const fn with_table_presets(mut self, payload: &'source [u8]) -> Self {
        self.extensions[3] = Some(payload);
        self
    }

    /// Set the complete TSA application preset extension payload.
    #[must_use]
    pub const fn with_application_presets(mut self, payload: &'source [u8]) -> Self {
        self.extensions[4] = Some(payload);
        self
    }

    /// Set complete unknown wrapper fields for exact preservation.
    #[must_use]
    pub const fn with_unknown_wrapper_fields(mut self, fields: &'source [&'source [u8]]) -> Self {
        self.unknown_wrapper = Some(fields);
        self
    }

    /// Set complete unknown base fields for exact preservation.
    #[must_use]
    pub const fn with_unknown_base_fields(mut self, fields: &'source [&'source [u8]]) -> Self {
        self.unknown_base = Some(fields);
        self
    }

    /// Validate and encode one fresh wrapper under finite aggregate limits.
    ///
    /// The supplied records remain borrowed for the duration of this call;
    /// the returned bytes own the complete wrapper and all fields.  Exactly
    /// one output allocation is admitted and performed after all nested
    /// validation and size checks have passed.
    pub fn encode(self, options: DecodeOptions) -> Result<Vec<u8>, DecodeError> {
        validate_options(&[], options)?;
        if options.max_allocations < 1 {
            return Err(DecodeError::resource(
                DecodeLimit::Allocations,
                1,
                options.max_allocations,
            ));
        }
        let mut budget = Budget::new(&[], options);
        let mut inner_bytes = 0usize;

        if let Some(payload) = self.legacy {
            builder_payload(
                LEGACY_STYLESHEET_FIELD,
                payload,
                3,
                &mut budget,
                validate_reference,
            )?;
            add_builder_bytes(
                &mut inner_bytes,
                encoded_field_len(1, payload.len()),
                options,
            )?;
        }
        if let Some(identifier) = self.identifier {
            builder_simple_field(THEME_IDENTIFIER_FIELD, identifier.as_bytes(), &mut budget)?;
            add_builder_bytes(
                &mut inner_bytes,
                encoded_field_len(THEME_IDENTIFIER_FIELD, identifier.len()),
                options,
            )?;
        }
        if let Some(payload) = self.document {
            builder_payload(
                DOCUMENT_STYLESHEET_FIELD,
                payload,
                3,
                &mut budget,
                validate_reference,
            )?;
            add_builder_bytes(
                &mut inner_bytes,
                encoded_field_len(DOCUMENT_STYLESHEET_FIELD, payload.len()),
                options,
            )?;
        }
        for payload in self.old_uuids.unwrap_or_default().iter().copied() {
            builder_payload(
                OLD_PRESET_UUIDS_FIELD,
                payload,
                3,
                &mut budget,
                validate_uuid,
            )?;
            add_builder_bytes(
                &mut inner_bytes,
                encoded_field_len(OLD_PRESET_UUIDS_FIELD, payload.len()),
                options,
            )?;
        }
        for payload in self.new_uuids.unwrap_or_default().iter().copied() {
            builder_payload(
                NEW_PRESET_UUIDS_FIELD,
                payload,
                3,
                &mut budget,
                validate_uuid,
            )?;
            add_builder_bytes(
                &mut inner_bytes,
                encoded_field_len(NEW_PRESET_UUIDS_FIELD, payload.len()),
                options,
            )?;
        }
        for payload in self.colors.unwrap_or_default().iter().copied() {
            builder_payload(COLOR_PRESETS_FIELD, payload, 3, &mut budget, validate_color)?;
            add_builder_bytes(
                &mut inner_bytes,
                encoded_field_len(COLOR_PRESETS_FIELD, payload.len()),
                options,
            )?;
        }
        for (index, payload) in self.extensions.iter().copied().enumerate() {
            if let Some(payload) = payload {
                let number = EXTENSION_FIELDS[index];
                builder_payload(number, payload, 3, &mut budget, |payload, depth, budget| {
                    validate_theme_extension(payload, number, depth, budget)
                })?;
                add_builder_bytes(
                    &mut inner_bytes,
                    encoded_field_len(number, payload.len()),
                    options,
                )?;
            }
        }
        for field in self.unknown_base.unwrap_or_default().iter().copied() {
            validate_unknown_builder_field(field, RawFieldScope::Base, 2, &mut budget, options)?;
            add_builder_bytes(&mut inner_bytes, field.len(), options)?;
        }

        let mut output_bytes = encoded_field_len(THEME_SUPER_FIELD, inner_bytes);
        budget.field()?;
        for field in self.unknown_wrapper.unwrap_or_default().iter().copied() {
            validate_unknown_builder_field(field, RawFieldScope::Wrapper, 1, &mut budget, options)?;
            output_bytes = output_bytes
                .checked_add(field.len())
                .ok_or_else(|| output_overflow(options.max_output_bytes))?;
        }
        budget.charge_work(output_bytes)?;
        if output_bytes > options.max_output_bytes {
            return Err(DecodeError::resource(
                DecodeLimit::OutputBytes,
                output_bytes,
                options.max_output_bytes,
            ));
        }
        if output_bytes > options.max_retained_bytes {
            return Err(DecodeError::resource(
                DecodeLimit::RetainedBytes,
                output_bytes,
                options.max_retained_bytes,
            ));
        }
        if output_bytes > options.max_scratch_bytes {
            return Err(DecodeError::resource(
                DecodeLimit::ScratchBytes,
                output_bytes,
                options.max_scratch_bytes,
            ));
        }

        let mut output = Vec::new();
        output
            .try_reserve_exact(output_bytes)
            .map_err(|_| DecodeError::allocation(output_bytes))?;
        push_varint((u64::from(THEME_SUPER_FIELD) << 3) | 2, &mut output);
        push_varint(inner_bytes as u64, &mut output);
        if let Some(payload) = self.legacy {
            append_raw_field(&mut output, LEGACY_STYLESHEET_FIELD, payload);
        }
        if let Some(identifier) = self.identifier {
            append_raw_field(&mut output, THEME_IDENTIFIER_FIELD, identifier.as_bytes());
        }
        if let Some(payload) = self.document {
            append_raw_field(&mut output, DOCUMENT_STYLESHEET_FIELD, payload);
        }
        for payload in self.old_uuids.unwrap_or_default().iter().copied() {
            append_raw_field(&mut output, OLD_PRESET_UUIDS_FIELD, payload);
        }
        for payload in self.new_uuids.unwrap_or_default().iter().copied() {
            append_raw_field(&mut output, NEW_PRESET_UUIDS_FIELD, payload);
        }
        for payload in self.colors.unwrap_or_default().iter().copied() {
            append_raw_field(&mut output, COLOR_PRESETS_FIELD, payload);
        }
        for (index, payload) in self.extensions.iter().copied().enumerate() {
            if let Some(payload) = payload {
                append_raw_field(&mut output, EXTENSION_FIELDS[index], payload);
            }
        }
        for field in self.unknown_base.unwrap_or_default().iter().copied() {
            output.extend_from_slice(field);
        }
        for field in self.unknown_wrapper.unwrap_or_default().iter().copied() {
            output.extend_from_slice(field);
        }
        debug_assert_eq!(output.len(), output_bytes);
        Ok(output)
    }
}

fn builder_payload<F>(
    field_number: u32,
    payload: &[u8],
    depth: u32,
    budget: &mut Budget,
    validate: F,
) -> Result<(), DecodeError>
where
    F: FnOnce(&[u8], u32, &mut Budget) -> Result<(), DecodeError>,
{
    if payload.len() > budget.options.max_output_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::OutputBytes,
            payload.len(),
            budget.options.max_output_bytes,
        ));
    }
    budget.field()?;
    budget.charge_work(encoded_field_len(field_number, payload.len()))?;
    validate(payload, depth, budget)
}

fn builder_simple_field(
    field_number: u32,
    payload: &[u8],
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    if payload.len() > budget.options.max_output_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::OutputBytes,
            payload.len(),
            budget.options.max_output_bytes,
        ));
    }
    budget.field()?;
    budget.charge_work(encoded_field_len(field_number, payload.len()))
}

fn add_builder_bytes(
    total: &mut usize,
    amount: usize,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    *total = total
        .checked_add(amount)
        .ok_or_else(|| output_overflow(options.max_output_bytes))?;
    if *total > options.max_output_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::OutputBytes,
            *total,
            options.max_output_bytes,
        ));
    }
    Ok(())
}

fn validate_unknown_builder_field(
    source: &[u8],
    scope: RawFieldScope,
    depth: u32,
    budget: &mut Budget,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if source.is_empty() {
        return Err(DecodeError::invalid("theme builder unknown field is empty"));
    }
    if source.len() > options.max_output_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::OutputBytes,
            source.len(),
            options.max_output_bytes,
        ));
    }
    // Read only the first tag before the bounded scan.  Calling `next_field`
    // here would recursively skip an unknown group without charging depth or
    // work; the scan below is the sole structural traversal.
    budget.charge_work(source.len().min(10))?;
    let (tag, _) = read_varint(source, 0)?;
    let number = u32::try_from(tag >> 3)
        .map_err(|_| DecodeError::invalid("theme builder unknown field overflows u32"))?;
    let known = match scope {
        RawFieldScope::Wrapper => number == THEME_SUPER_FIELD,
        RawFieldScope::Base => is_known_base_or_extension(number),
    };
    if known {
        return Err(DecodeError::invalid(
            "theme builder unknown field uses a known field number",
        ));
    }
    let mut top_fields = 0usize;
    let consumed = scan_fields(source, depth, None, budget, |_| {
        top_fields = top_fields
            .checked_add(1)
            .ok_or_else(|| field_overflow(options.max_fields))?;
        Ok(())
    })?;
    if consumed != source.len() || top_fields != 1 {
        return Err(DecodeError::invalid(
            "theme builder unknown field must contain exactly one field",
        ));
    }
    Ok(())
}

impl Default for ThemeArchiveBuilder<'_> {
    fn default() -> Self {
        Self::new()
    }
}
