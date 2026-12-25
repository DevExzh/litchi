use super::{
    CustomFormatListWrite, CustomFormatWrite, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, RewriteExecutionLimits, RewriteExecutionRequirements, RewriteOutput,
    canonical_requirements, check_options, check_requirements, custom_format_canonical_len,
    custom_format_list_canonical_len, custom_format_list_matches_write,
    custom_format_list_materialization, custom_format_list_rewrite_len,
    custom_format_list_write_text_bytes, custom_format_matches_write,
    custom_format_materialization, custom_format_rewrite_len,
    decode_custom_format_list_with_report, decode_custom_format_with_report,
    emit_custom_format_canonical, emit_custom_format_list_canonical,
    emit_custom_format_list_rewrite, emit_custom_format_rewrite, report_from_requirements,
    rewrite_requirements, validate_custom_format_list_write, validate_custom_format_write,
    write_counts,
};

/// Prepared source-preserving custom-format rewrite.
#[derive(Debug, Clone, Copy)]
pub struct PreparedCustomFormatRewrite<'source, 'conditions> {
    source: &'source [u8],
    write: CustomFormatWrite<'source, 'conditions>,
    output_bytes: usize,
    requirements: RewriteExecutionRequirements,
    verify_options: DecodeOptions,
}

impl PreparedCustomFormatRewrite<'_, '_> {
    /// Return measured finite execution requirements.
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Return requirements in report form.
    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        report_from_requirements(self.requirements)
    }

    /// Emit, strictly read back, and publish a source-preserving candidate.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_requirements(self.requirements, limits)?;
        let mut bytes = Vec::new();
        bytes.try_reserve_exact(self.output_bytes).map_err(|_| {
            DecodeError::limited(DecodeLimit::Allocation {
                requested: self.output_bytes,
            })
        })?;
        emit_custom_format_rewrite(&mut bytes, self.source, self.write)?;
        if bytes.len() != self.output_bytes {
            return Err(DecodeError::invalid());
        }
        let (snapshot, report) = decode_custom_format_with_report(&bytes, self.verify_options)?;
        if report.fields() != self.requirements.fields()
            || !custom_format_matches_write(snapshot, self.write)?
        {
            return Err(DecodeError::invalid());
        }
        Ok(RewriteOutput {
            bytes,
            report: report_from_requirements(self.requirements),
        })
    }
}

/// Prepared canonical custom-format append.
#[derive(Debug, Clone, Copy)]
pub struct PreparedCustomFormatWrite<'source, 'conditions> {
    write: CustomFormatWrite<'source, 'conditions>,
    output_bytes: usize,
    requirements: RewriteExecutionRequirements,
    verify_options: DecodeOptions,
}

impl PreparedCustomFormatWrite<'_, '_> {
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        report_from_requirements(self.requirements)
    }

    /// Emit and strictly read back a canonical custom archive.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_requirements(self.requirements, limits)?;
        let mut bytes = Vec::new();
        bytes.try_reserve_exact(self.output_bytes).map_err(|_| {
            DecodeError::limited(DecodeLimit::Allocation {
                requested: self.output_bytes,
            })
        })?;
        emit_custom_format_canonical(&mut bytes, self.write)?;
        if bytes.len() != self.output_bytes {
            return Err(DecodeError::invalid());
        }
        let (snapshot, report) = decode_custom_format_with_report(&bytes, self.verify_options)?;
        if report.fields() != self.requirements.fields()
            || !custom_format_matches_write(snapshot, self.write)?
        {
            return Err(DecodeError::invalid());
        }
        Ok(RewriteOutput {
            bytes,
            report: report_from_requirements(self.requirements),
        })
    }
}

/// Prepared source-preserving custom-format-list rewrite.
#[derive(Debug, Clone, Copy)]
pub struct PreparedCustomFormatListRewrite<'source, 'items> {
    source: &'source [u8],
    write: CustomFormatListWrite<'source, 'items>,
    output_bytes: usize,
    requirements: RewriteExecutionRequirements,
    verify_options: DecodeOptions,
}

impl PreparedCustomFormatListRewrite<'_, '_> {
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        report_from_requirements(self.requirements)
    }

    /// Emit, strictly read back, and publish a registry rewrite.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_requirements(self.requirements, limits)?;
        let mut bytes = Vec::new();
        bytes.try_reserve_exact(self.output_bytes).map_err(|_| {
            DecodeError::limited(DecodeLimit::Allocation {
                requested: self.output_bytes,
            })
        })?;
        emit_custom_format_list_rewrite(&mut bytes, self.source, self.write)?;
        if bytes.len() != self.output_bytes {
            return Err(DecodeError::invalid());
        }
        let (snapshot, report) =
            decode_custom_format_list_with_report(&bytes, self.verify_options)?;
        if report.fields() != self.requirements.fields()
            || !custom_format_list_matches_write(snapshot, self.write)?
        {
            return Err(DecodeError::invalid());
        }
        Ok(RewriteOutput {
            bytes,
            report: report_from_requirements(self.requirements),
        })
    }
}

/// Prepared canonical custom-format-list append.
#[derive(Debug, Clone, Copy)]
pub struct PreparedCustomFormatListWrite<'source, 'items> {
    write: CustomFormatListWrite<'source, 'items>,
    output_bytes: usize,
    requirements: RewriteExecutionRequirements,
    verify_options: DecodeOptions,
}

impl PreparedCustomFormatListWrite<'_, '_> {
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        report_from_requirements(self.requirements)
    }

    /// Emit and strictly read back a canonical registry payload.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_requirements(self.requirements, limits)?;
        let mut bytes = Vec::new();
        bytes.try_reserve_exact(self.output_bytes).map_err(|_| {
            DecodeError::limited(DecodeLimit::Allocation {
                requested: self.output_bytes,
            })
        })?;
        emit_custom_format_list_canonical(&mut bytes, self.write)?;
        if bytes.len() != self.output_bytes {
            return Err(DecodeError::invalid());
        }
        let (snapshot, report) =
            decode_custom_format_list_with_report(&bytes, self.verify_options)?;
        if report.fields() != self.requirements.fields()
            || !custom_format_list_matches_write(snapshot, self.write)?
        {
            return Err(DecodeError::invalid());
        }
        Ok(RewriteOutput {
            bytes,
            report: report_from_requirements(self.requirements),
        })
    }
}

/// Prepare a source-preserving archive rewrite.
pub fn prepare_custom_format_rewrite<'source, 'conditions>(
    source: &'source [u8],
    write: CustomFormatWrite<'source, 'conditions>,
    options: DecodeOptions,
) -> Result<PreparedCustomFormatRewrite<'source, 'conditions>, DecodeError> {
    validate_custom_format_write(write)?;
    let (snapshot, source_report) = decode_custom_format_with_report(source, options)?;
    if snapshot.condition_count() != write.conditions().len()
        || snapshot.format_type() != write.format_type()
    {
        return Err(DecodeError::invalid());
    }
    let output_bytes = custom_format_rewrite_len(source, write)?;
    let candidate_text_bytes = write_counts(write)?.text_bytes;
    let requirements = rewrite_requirements(
        source,
        source_report,
        output_bytes,
        source_report.formats(),
        source_report.conditions(),
        source_report.references(),
        candidate_text_bytes,
        custom_format_materialization(write.conditions().len())?,
    )?;
    check_options(requirements, options)?;
    Ok(PreparedCustomFormatRewrite {
        source,
        write,
        output_bytes,
        requirements,
        verify_options: options,
    })
}

/// Rewrite one source-preserving custom archive.
pub fn rewrite_custom_format(
    source: &[u8],
    write: CustomFormatWrite<'_, '_>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_custom_format_rewrite(source, write, options)?;
    prepared.execute(RewriteExecutionLimits::exact(
        prepared.execution_requirements(),
    ))
}

/// Compatibility spelling for table-cell custom archives.
pub use rewrite_custom_format as rewrite_table_cell_custom_format;

/// Prepare a canonical custom archive append.
pub fn prepare_custom_format_write<'source, 'conditions>(
    write: CustomFormatWrite<'source, 'conditions>,
    options: DecodeOptions,
) -> Result<PreparedCustomFormatWrite<'source, 'conditions>, DecodeError> {
    validate_custom_format_write(write)?;
    let output_bytes = custom_format_canonical_len(write)?;
    let counts = write_counts(write)?;
    let requirements = canonical_requirements(
        output_bytes,
        counts.fields,
        counts.work,
        counts.max_depth,
        0,
        1,
        counts.conditions,
        counts.text_bytes,
        output_bytes,
        custom_format_materialization(counts.conditions)?,
    )?;
    check_options(requirements, options)?;
    Ok(PreparedCustomFormatWrite {
        write,
        output_bytes,
        requirements,
        verify_options: options,
    })
}

/// Compatibility spelling for canonical custom archive append.
pub use prepare_custom_format_write as prepare_custom_format_append;

/// Emit one canonical custom archive.
pub fn canonical_custom_format(
    write: CustomFormatWrite<'_, '_>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_custom_format_write(write, options)?;
    prepared.execute(RewriteExecutionLimits::exact(
        prepared.execution_requirements(),
    ))
}

/// Prepare a source-preserving registry rewrite.  UUID/archive counts must
/// remain parallel and unchanged; append/remove operations use the canonical
/// list writer instead.
pub fn prepare_custom_format_list_rewrite<'source, 'items>(
    source: &'source [u8],
    write: CustomFormatListWrite<'source, 'items>,
    options: DecodeOptions,
) -> Result<PreparedCustomFormatListRewrite<'source, 'items>, DecodeError> {
    validate_custom_format_list_write(write)?;
    let (snapshot, source_report) = decode_custom_format_list_with_report(source, options)?;
    if snapshot.uuid_count() != write.uuids().len()
        || snapshot.format_count() != write.custom_formats().len()
    {
        return Err(DecodeError::invalid());
    }
    let output_bytes = custom_format_list_rewrite_len(source, write)?;
    let candidate_text_bytes = custom_format_list_write_text_bytes(write)?;
    let requirements = rewrite_requirements(
        source,
        source_report,
        output_bytes,
        source_report.formats(),
        source_report.conditions(),
        source_report.references(),
        candidate_text_bytes,
        custom_format_list_materialization(write)?,
    )?;
    check_options(requirements, options)?;
    Ok(PreparedCustomFormatListRewrite {
        source,
        write,
        output_bytes,
        requirements,
        verify_options: options,
    })
}

/// Rewrite one source-preserving custom-format registry.
pub fn rewrite_custom_format_list(
    source: &[u8],
    write: CustomFormatListWrite<'_, '_>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_custom_format_list_rewrite(source, write, options)?;
    prepared.execute(RewriteExecutionLimits::exact(
        prepared.execution_requirements(),
    ))
}

/// Prepare a canonical custom-format registry append/write.
pub fn prepare_custom_format_list_write<'source, 'items>(
    write: CustomFormatListWrite<'source, 'items>,
    options: DecodeOptions,
) -> Result<PreparedCustomFormatListWrite<'source, 'items>, DecodeError> {
    validate_custom_format_list_write(write)?;
    let output_bytes = custom_format_list_canonical_len(write)?;
    let mut fields = 0usize;
    let mut work = 0usize;
    let mut formats = 0usize;
    let mut conditions = 0usize;
    let mut text = 0usize;
    let mut max_depth = 0u32;
    for custom_format in write.custom_formats() {
        let counts = write_counts(*custom_format)?;
        fields = fields
            .checked_add(counts.fields)
            .ok_or_else(DecodeError::invalid)?;
        work = work
            .checked_add(counts.work)
            .ok_or_else(DecodeError::invalid)?;
        conditions = conditions
            .checked_add(counts.conditions)
            .ok_or_else(DecodeError::invalid)?;
        text = text
            .checked_add(counts.text_bytes)
            .ok_or_else(DecodeError::invalid)?;
        max_depth = max_depth.max(counts.max_depth);
        formats = formats.checked_add(1).ok_or_else(DecodeError::invalid)?;
    }
    fields = fields
        .checked_add(
            write
                .uuids()
                .len()
                .checked_mul(3)
                .ok_or_else(DecodeError::invalid)?,
        )
        .ok_or_else(DecodeError::invalid)?;
    // Each archive also has one outer list field (field 2); the per-archive
    // count returned by `write_counts` begins at the archive payload itself.
    fields = fields
        .checked_add(formats)
        .ok_or_else(DecodeError::invalid)?;
    work = work
        .checked_add(output_bytes)
        .ok_or_else(DecodeError::invalid)?;
    let requirements = canonical_requirements(
        output_bytes,
        fields,
        work,
        max_depth,
        write.uuids().len(),
        formats,
        conditions,
        text,
        output_bytes,
        custom_format_list_materialization(write)?,
    )?;
    check_options(requirements, options)?;
    Ok(PreparedCustomFormatListWrite {
        write,
        output_bytes,
        requirements,
        verify_options: options,
    })
}

/// Emit a canonical custom-format registry.
pub fn canonical_custom_format_list(
    write: CustomFormatListWrite<'_, '_>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_custom_format_list_write(write, options)?;
    prepared.execute(RewriteExecutionLimits::exact(
        prepared.execution_requirements(),
    ))
}

/// Compatibility spelling for table-cell custom registries.
pub use canonical_custom_format_list as canonical_table_cell_custom_format_list;

// ---------------------------------------------------------------------------
// Borrowed iterators
// ---------------------------------------------------------------------------
