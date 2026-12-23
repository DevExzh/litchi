use super::{
    DecodeError, DecodeLimit, DecodeOptions, Patch, THEME_DEFAULT_TEMPLATE_FIELD,
    THEME_DEFAULT_TEMPLATE_GUESS_FIELD, THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD,
    THEME_LIVE_VIDEO_FIELD, THEME_SUPER_FIELD, THEME_TEMPLATES_FIELD, THEME_UUID_FIELD,
    ThemeReferenceSnapshot, admit_output, append_length_delimited, append_reference_field,
    append_varint_field, checked_add, decode_theme_archive, encoded_field_len,
    encoded_reference_field_len, encoded_reference_payload_len, reference_field_count,
    validate_options, validate_reference_identifier, validate_reference_slice,
};

/// Exact finite requirements computed before a fresh outer theme allocation.
#[derive(Debug)]
pub struct ThemeArchiveEncodeRequirements<'source> {
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
    pub(super) template_references: usize,
    pub(super) candidate_fields: usize,
    pub(super) candidate_work: usize,
    pub(super) source: ThemeArchiveBuilder<'source>,
}

impl ThemeArchiveEncodeRequirements<'_> {
    /// Exact encoded outer theme length.
    #[must_use]
    pub const fn output_bytes(&self) -> usize {
        self.output_bytes
    }

    /// Aggregate measured field visits, including candidate validation.
    #[must_use]
    pub const fn fields(&self) -> usize {
        self.fields
    }

    /// Aggregate measured work, including candidate validation.
    #[must_use]
    pub const fn work_bytes(&self) -> usize {
        self.work_bytes
    }

    /// Maximum nested reference depth.
    #[must_use]
    pub const fn max_depth(&self) -> u32 {
        self.max_depth
    }

    /// Logical output allocations.
    #[must_use]
    pub const fn allocations(&self) -> usize {
        self.allocations
    }

    /// Source and candidate bytes retained during the encode/readback phase.
    #[must_use]
    pub const fn retained_bytes(&self) -> usize {
        self.retained_bytes
    }

    /// Candidate staging bytes.
    #[must_use]
    pub const fn scratch_bytes(&self) -> usize {
        self.scratch_bytes
    }

    /// Number of template references admitted by the candidate decoder.
    #[must_use]
    pub const fn template_references(&self) -> usize {
        self.template_references
    }

    /// Convert this measurement into exact ceilings for [`ThemeArchiveBuilder::encode`].
    #[must_use]
    pub const fn exact_options(&self) -> DecodeOptions {
        DecodeOptions::new(
            if self.output_bytes == 0 {
                1
            } else {
                self.output_bytes
            },
            self.fields,
            self.work_bytes,
            if self.max_depth == 0 {
                1
            } else {
                self.max_depth
            },
        )
        .with_max_output_bytes(self.output_bytes)
        .with_max_allocations(if self.allocations == 0 {
            1
        } else {
            self.allocations
        })
        .with_max_retained_bytes(self.retained_bytes)
        .with_max_scratch_bytes(self.scratch_bytes)
        .with_max_template_references(self.template_references)
    }
}

/// A source-preserving mutation of selected outer fields.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ThemeArchiveWrite<'source> {
    pub(super) super_bytes: Patch<&'source [u8]>,
    pub(super) templates: Option<&'source [ThemeReferenceSnapshot]>,
    pub(super) uuid: Patch<&'source str>,
    pub(super) default_template_slide_node: Patch<ThemeReferenceSnapshot>,
    pub(super) default_template_slide_node_reference: Patch<ThemeReferenceSnapshot>,
    pub(super) default_template_slide_node_is_our_best_guess: Patch<bool>,
    pub(super) live_video_source_collection: Patch<ThemeReferenceSnapshot>,
}

impl<'source> ThemeArchiveWrite<'source> {
    /// Build a no-op mutation preserving every source span.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            super_bytes: Patch::Preserve,
            templates: None,
            uuid: Patch::Preserve,
            default_template_slide_node: Patch::Preserve,
            default_template_slide_node_reference: Patch::Preserve,
            default_template_slide_node_is_our_best_guess: Patch::Preserve,
            live_video_source_collection: Patch::Preserve,
        }
    }

    /// Replace the opaque TSS theme payload.
    #[must_use]
    pub const fn with_super(mut self, payload: &'source [u8]) -> Self {
        self.super_bytes = Patch::Replace(payload);
        self
    }

    /// Replace all template references. An empty slice removes field two.
    #[must_use]
    pub const fn with_templates(mut self, templates: &'source [ThemeReferenceSnapshot]) -> Self {
        self.templates = Some(templates);
        self
    }

    /// Replace the UUID string.
    #[must_use]
    pub const fn with_uuid(mut self, uuid: &'source str) -> Self {
        self.uuid = Patch::Replace(uuid);
        self
    }

    /// Remove the UUID field.
    #[must_use]
    pub const fn clear_uuid(mut self) -> Self {
        self.uuid = Patch::Clear;
        self
    }

    /// Replace the default slide-node reference.
    #[must_use]
    pub const fn with_default_template_slide_node(
        mut self,
        reference: ThemeReferenceSnapshot,
    ) -> Self {
        self.default_template_slide_node = Patch::Replace(reference);
        self
    }

    /// Remove the default slide-node reference.
    #[must_use]
    pub const fn clear_default_template_slide_node(mut self) -> Self {
        self.default_template_slide_node = Patch::Clear;
        self
    }

    /// Replace the default slide-node reference object.
    #[must_use]
    pub const fn with_default_template_slide_node_reference(
        mut self,
        reference: ThemeReferenceSnapshot,
    ) -> Self {
        self.default_template_slide_node_reference = Patch::Replace(reference);
        self
    }

    /// Remove the default slide-node reference object.
    #[must_use]
    pub const fn clear_default_template_slide_node_reference(mut self) -> Self {
        self.default_template_slide_node_reference = Patch::Clear;
        self
    }

    /// Replace the default-reference heuristic flag.
    #[must_use]
    pub const fn with_default_template_slide_node_is_our_best_guess(mut self, value: bool) -> Self {
        self.default_template_slide_node_is_our_best_guess = Patch::Replace(value);
        self
    }

    /// Remove the default-reference heuristic flag.
    #[must_use]
    pub const fn clear_default_template_slide_node_is_our_best_guess(mut self) -> Self {
        self.default_template_slide_node_is_our_best_guess = Patch::Clear;
        self
    }

    /// Replace the live-video source collection reference.
    #[must_use]
    pub const fn with_live_video_source_collection(
        mut self,
        reference: ThemeReferenceSnapshot,
    ) -> Self {
        self.live_video_source_collection = Patch::Replace(reference);
        self
    }

    /// Remove the live-video source collection reference.
    #[must_use]
    pub const fn clear_live_video_source_collection(mut self) -> Self {
        self.live_video_source_collection = Patch::Clear;
        self
    }
}

impl Default for ThemeArchiveWrite<'_> {
    fn default() -> Self {
        Self::new()
    }
}

/// Bounded constructor for a fresh outer theme archive.
#[derive(Debug, Clone, Copy)]
pub struct ThemeArchiveBuilder<'source> {
    pub(super) super_bytes: Option<&'source [u8]>,
    pub(super) templates: &'source [ThemeReferenceSnapshot],
    pub(super) uuid: Option<&'source str>,
    pub(super) default_template_slide_node: Option<ThemeReferenceSnapshot>,
    pub(super) default_template_slide_node_reference: Option<ThemeReferenceSnapshot>,
    pub(super) default_template_slide_node_is_our_best_guess: Option<bool>,
    pub(super) live_video_source_collection: Option<ThemeReferenceSnapshot>,
}

impl<'source> ThemeArchiveBuilder<'source> {
    /// Build an empty constructor; `super` must be supplied before encoding.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            super_bytes: None,
            templates: &[],
            uuid: None,
            default_template_slide_node: None,
            default_template_slide_node_reference: None,
            default_template_slide_node_is_our_best_guess: None,
            live_video_source_collection: None,
        }
    }

    /// Set the opaque required TSS theme payload.
    #[must_use]
    pub const fn with_super(mut self, payload: &'source [u8]) -> Self {
        self.super_bytes = Some(payload);
        self
    }

    /// Set all template references in source order.
    #[must_use]
    pub const fn with_templates(mut self, templates: &'source [ThemeReferenceSnapshot]) -> Self {
        self.templates = templates;
        self
    }

    /// Set the optional UUID.
    #[must_use]
    pub const fn with_uuid(mut self, uuid: &'source str) -> Self {
        self.uuid = Some(uuid);
        self
    }

    /// Set the optional default slide-node reference.
    #[must_use]
    pub const fn with_default_template_slide_node(
        mut self,
        reference: ThemeReferenceSnapshot,
    ) -> Self {
        self.default_template_slide_node = Some(reference);
        self
    }

    /// Set the optional default slide-node reference object.
    #[must_use]
    pub const fn with_default_template_slide_node_reference(
        mut self,
        reference: ThemeReferenceSnapshot,
    ) -> Self {
        self.default_template_slide_node_reference = Some(reference);
        self
    }

    /// Set the optional default-reference heuristic flag.
    #[must_use]
    pub const fn with_default_template_slide_node_is_our_best_guess(mut self, value: bool) -> Self {
        self.default_template_slide_node_is_our_best_guess = Some(value);
        self
    }

    /// Set the optional live-video source collection reference.
    #[must_use]
    pub const fn with_live_video_source_collection(
        mut self,
        reference: ThemeReferenceSnapshot,
    ) -> Self {
        self.live_video_source_collection = Some(reference);
        self
    }

    /// Measure a fresh canonical outer archive before allocating its output.
    pub fn encode_requirements(
        self,
        options: DecodeOptions,
    ) -> Result<ThemeArchiveEncodeRequirements<'source>, DecodeError> {
        validate_options(options)?;
        let super_bytes = self
            .super_bytes
            .ok_or_else(|| DecodeError::missing("KN.ThemeArchive.super"))?;
        validate_reference_slice(self.templates, options)?;

        let mut output_len = encoded_field_len(THEME_SUPER_FIELD, super_bytes.len())?;
        let mut output_fields = 1usize;
        let mut template_payload_bytes = 0usize;
        let mut selected_nested_bytes = 0usize;
        let mut has_nested_reference = false;
        for reference in self.templates {
            output_len = checked_add(
                output_len,
                encoded_reference_field_len(THEME_TEMPLATES_FIELD, *reference),
                options.max_output_bytes,
            )?;
            output_fields = output_fields
                .checked_add(1 + reference_field_count(*reference))
                .ok_or_else(|| {
                    DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
                })?;
            template_payload_bytes = template_payload_bytes
                .checked_add(encoded_reference_payload_len(*reference))
                .ok_or_else(|| {
                    DecodeError::resource(
                        DecodeLimit::WorkBytes,
                        usize::MAX,
                        options.max_work_bytes,
                    )
                })?;
            has_nested_reference = true;
        }
        if let Some(uuid) = self.uuid {
            output_len = checked_add(
                output_len,
                encoded_field_len(THEME_UUID_FIELD, uuid.len())?,
                options.max_output_bytes,
            )?;
            output_fields = output_fields.checked_add(1).ok_or_else(|| {
                DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
            })?;
        }
        for (field, reference) in [
            (
                THEME_DEFAULT_TEMPLATE_FIELD,
                self.default_template_slide_node,
            ),
            (
                THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD,
                self.default_template_slide_node_reference,
            ),
            (THEME_LIVE_VIDEO_FIELD, self.live_video_source_collection),
        ] {
            if let Some(reference) = reference {
                validate_reference_identifier(reference)?;
                output_len = checked_add(
                    output_len,
                    encoded_reference_field_len(field, reference),
                    options.max_output_bytes,
                )?;
                output_fields = output_fields
                    .checked_add(1 + reference_field_count(reference))
                    .ok_or_else(|| {
                        DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
                    })?;
                selected_nested_bytes = selected_nested_bytes
                    .checked_add(encoded_reference_payload_len(reference))
                    .ok_or_else(|| {
                        DecodeError::resource(
                            DecodeLimit::WorkBytes,
                            usize::MAX,
                            options.max_work_bytes,
                        )
                    })?;
                has_nested_reference = true;
            }
        }
        if self.default_template_slide_node_is_our_best_guess.is_some() {
            output_len = checked_add(output_len, 2, options.max_output_bytes)?;
            output_fields = output_fields.checked_add(1).ok_or_else(|| {
                DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
            })?;
        }

        let candidate_fields = output_fields.checked_mul(3).ok_or_else(|| {
            DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
        })?;
        let candidate_work = output_len
            .checked_mul(3)
            .and_then(|value| {
                template_payload_bytes
                    .checked_mul(2)
                    .and_then(|amount| value.checked_add(amount))
            })
            .and_then(|value| {
                selected_nested_bytes
                    .checked_mul(2)
                    .and_then(|amount| value.checked_add(amount))
            })
            .ok_or_else(|| {
                DecodeError::resource(DecodeLimit::WorkBytes, usize::MAX, options.max_work_bytes)
            })?;
        let work = output_len
            .checked_add(output_fields)
            .and_then(|value| value.checked_add(candidate_work))
            .ok_or_else(|| {
                DecodeError::resource(DecodeLimit::WorkBytes, usize::MAX, options.max_work_bytes)
            })?;
        let fields = output_fields.checked_add(candidate_fields).ok_or_else(|| {
            DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
        })?;
        let max_depth = if has_nested_reference { 2 } else { 1 };
        if options.recursion_limit < max_depth {
            return Err(DecodeError::resource(
                DecodeLimit::Nesting,
                max_depth as usize,
                options.recursion_limit as usize,
            ));
        }
        admit_output(
            &options, output_len, fields, work, 1, output_len, output_len,
        )?;
        Ok(ThemeArchiveEncodeRequirements {
            output_bytes: output_len,
            fields,
            work_bytes: work,
            max_depth,
            allocations: 1,
            retained_bytes: output_len,
            scratch_bytes: output_len,
            template_references: self.templates.len(),
            candidate_fields,
            candidate_work,
            source: self,
        })
    }

    /// Encode a fresh canonical outer archive after all resource admission.
    pub fn encode(self, options: DecodeOptions) -> Result<Vec<u8>, DecodeError> {
        let requirements = self.encode_requirements(options)?;
        requirements.encode()
    }
}

impl<'source> ThemeArchiveEncodeRequirements<'source> {
    /// Consume this prepared token and encode its exact borrowed builder.
    ///
    /// The requirement token is intentionally not `Clone` or `Copy`. Its
    /// lifetime keeps every source slice borrowed until this consuming call,
    /// and execution cannot be redirected to a builder whose content was not
    /// measured.
    pub fn encode(self) -> Result<Vec<u8>, DecodeError> {
        let ThemeArchiveEncodeRequirements {
            output_bytes,
            max_depth,
            candidate_fields,
            candidate_work,
            source,
            ..
        } = self;
        let output_len = output_bytes;
        let super_bytes = source
            .super_bytes
            .ok_or_else(|| DecodeError::missing("KN.ThemeArchive.super"))?;
        let mut output = Vec::new();
        output
            .try_reserve_exact(output_len)
            .map_err(|_| DecodeError::allocation(output_len))?;
        append_length_delimited(&mut output, THEME_SUPER_FIELD, super_bytes);
        for reference in source.templates {
            append_reference_field(&mut output, THEME_TEMPLATES_FIELD, *reference);
        }
        if let Some(uuid) = source.uuid {
            append_length_delimited(&mut output, THEME_UUID_FIELD, uuid.as_bytes());
        }
        if let Some(reference) = source.default_template_slide_node {
            append_reference_field(&mut output, THEME_DEFAULT_TEMPLATE_FIELD, reference);
        }
        if let Some(reference) = source.default_template_slide_node_reference {
            append_reference_field(
                &mut output,
                THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD,
                reference,
            );
        }
        if let Some(value) = source.default_template_slide_node_is_our_best_guess {
            append_varint_field(
                &mut output,
                THEME_DEFAULT_TEMPLATE_GUESS_FIELD,
                u64::from(value),
            );
        }
        if let Some(reference) = source.live_video_source_collection {
            append_reference_field(&mut output, THEME_LIVE_VIDEO_FIELD, reference);
        }
        debug_assert_eq!(output.len(), output_len);
        let candidate_options = DecodeOptions::new(
            output.len().max(1),
            candidate_fields,
            candidate_work,
            max_depth,
        )
        .with_max_output_bytes(output.len())
        .with_max_allocations(0)
        .with_max_retained_bytes(output.len())
        .with_max_scratch_bytes(0)
        .with_max_template_references(source.templates.len());
        decode_theme_archive(&output, candidate_options)?;
        Ok(output)
    }
}

impl Default for ThemeArchiveBuilder<'_> {
    fn default() -> Self {
        Self::new()
    }
}
