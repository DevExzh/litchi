use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, RewriteExecutionLimits,
    RewriteExecutionRequirements, RewriteOutput, SLIDER_INTERACTION_TYPE,
    STAR_RATING_INTERACTION_TYPE, STEPPER_INTERACTION_TYPE, cell_spec_output_len, check_options,
    check_requirements, control_cell_spec_output_len, control_format_field_count,
    control_format_output_len, control_format_text_bytes, decode_cell_spec_with_report,
    decode_control_cell_spec_with_report, decode_control_format_with_report,
    decode_popup_menu_model_with_report, emit_cell_spec, emit_control_cell_spec,
    emit_control_format, emit_popup_model, encoded_varint_len, popup_model_output_len,
    popup_model_work_bytes, report_from_requirements, validate_control_cell_spec_values,
    validate_control_format_write, validate_text,
};

/// Prepared canonical `PopUpMenuModel` write. Preparation allocates no
/// candidate bytes and only borrows caller-owned item text.
#[derive(Debug, Clone, Copy)]
pub struct PreparedPopUpMenuModelWrite<'items> {
    items: &'items [&'items str],
    requirements: RewriteExecutionRequirements,
    verify_options: DecodeOptions,
}

impl<'items> PreparedPopUpMenuModelWrite<'items> {
    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        report_from_requirements(self.requirements)
    }
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_requirements(self.requirements, limits)?;
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| {
                DecodeError::limited(DecodeLimit::Allocation {
                    requested: self.requirements.output_bytes,
                })
            })?;
        emit_popup_model(&mut bytes, self.items)?;
        verify_popup_model_candidate(&bytes, self.verify_options, self.requirements)?;
        Ok(RewriteOutput {
            bytes,
            report: report_from_requirements(self.requirements),
        })
    }
}

/// Prepared canonical popup `CellSpecArchive` write.
#[derive(Debug, Clone, Copy)]
pub struct PreparedCellSpecWrite {
    model_identifier: u64,
    starts_with_first: bool,
    requirements: RewriteExecutionRequirements,
    verify_options: DecodeOptions,
}

/// Prepared canonical write for one checkbox, star-rating, slider, or
/// stepper `CellSpecArchive`.
#[derive(Debug, Clone, Copy)]
pub struct PreparedControlCellSpecWrite {
    interaction_type: u32,
    range_control_min: Option<f64>,
    range_control_max: Option<f64>,
    range_control_inc: Option<f64>,
    requirements: RewriteExecutionRequirements,
    verify_options: DecodeOptions,
}

impl PreparedControlCellSpecWrite {
    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        report_from_requirements(self.requirements)
    }

    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_requirements(self.requirements, limits)?;
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| {
                DecodeError::limited(DecodeLimit::Allocation {
                    requested: self.requirements.output_bytes,
                })
            })?;
        emit_control_cell_spec(
            &mut bytes,
            self.interaction_type,
            self.range_control_min,
            self.range_control_max,
            self.range_control_inc,
        )?;
        verify_control_cell_spec_candidate(&bytes, self.verify_options, self.requirements)?;
        Ok(RewriteOutput {
            bytes,
            report: report_from_requirements(self.requirements),
        })
    }
}

/// Archive-free control-format values for a canonical `FormatStructArchive`.
///
/// The fields mirror the native display-format scalar surface (TSK fields
/// 1--16).  Control range metadata lives in `CellSpecArchive` and is not part
/// of this write bundle.  Unknown source fields are intentionally not copied
/// by the creation-only canonical writer; source-preserving package rewrites
/// must retain the original payload and patch only selected fields.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ControlFormatWrite<'source> {
    pub(super) format_type: u32,
    pub(super) decimal_places: Option<u32>,
    pub(super) currency_code: Option<&'source str>,
    pub(super) negative_style: Option<u32>,
    pub(super) show_thousands_separator: Option<bool>,
    pub(super) use_accounting_style: Option<bool>,
    pub(super) duration_style: Option<u32>,
    pub(super) base: Option<u32>,
    pub(super) base_places: Option<u32>,
    pub(super) base_use_minus_sign: Option<bool>,
    pub(super) fraction_accuracy: Option<u32>,
    pub(super) suppress_date_format: Option<bool>,
    pub(super) suppress_time_format: Option<bool>,
    pub(super) date_time_format: Option<&'source str>,
    pub(super) duration_unit_largest: Option<u32>,
    pub(super) duration_unit_smallest: Option<u32>,
}

impl<'source> ControlFormatWrite<'source> {
    #[must_use]
    pub const fn new(format_type: u32) -> Self {
        Self {
            format_type,
            decimal_places: None,
            currency_code: None,
            negative_style: None,
            show_thousands_separator: None,
            use_accounting_style: None,
            duration_style: None,
            base: None,
            base_places: None,
            base_use_minus_sign: None,
            fraction_accuracy: None,
            suppress_date_format: None,
            suppress_time_format: None,
            date_time_format: None,
            duration_unit_largest: None,
            duration_unit_smallest: None,
        }
    }
    #[must_use]
    pub const fn format_type(self) -> u32 {
        self.format_type
    }
    #[must_use]
    pub const fn with_decimal_places(mut self, value: u32) -> Self {
        self.decimal_places = Some(value);
        self
    }
    #[must_use]
    pub const fn with_currency_code(mut self, value: &'source str) -> Self {
        self.currency_code = Some(value);
        self
    }
    #[must_use]
    pub const fn with_negative_style(mut self, value: u32) -> Self {
        self.negative_style = Some(value);
        self
    }
    #[must_use]
    pub const fn with_show_thousands_separator(mut self, value: bool) -> Self {
        self.show_thousands_separator = Some(value);
        self
    }
    #[must_use]
    pub const fn with_use_accounting_style(mut self, value: bool) -> Self {
        self.use_accounting_style = Some(value);
        self
    }
    #[must_use]
    pub const fn with_duration_style(mut self, value: u32) -> Self {
        self.duration_style = Some(value);
        self
    }
    #[must_use]
    pub const fn with_base(mut self, value: u32) -> Self {
        self.base = Some(value);
        self
    }
    #[must_use]
    pub const fn with_base_places(mut self, value: u32) -> Self {
        self.base_places = Some(value);
        self
    }
    #[must_use]
    pub const fn with_base_use_minus_sign(mut self, value: bool) -> Self {
        self.base_use_minus_sign = Some(value);
        self
    }
    #[must_use]
    pub const fn with_fraction_accuracy(mut self, value: u32) -> Self {
        self.fraction_accuracy = Some(value);
        self
    }
    #[must_use]
    pub const fn with_suppress_date_format(mut self, value: bool) -> Self {
        self.suppress_date_format = Some(value);
        self
    }
    #[must_use]
    pub const fn with_suppress_time_format(mut self, value: bool) -> Self {
        self.suppress_time_format = Some(value);
        self
    }
    #[must_use]
    pub const fn with_date_time_format(mut self, value: &'source str) -> Self {
        self.date_time_format = Some(value);
        self
    }
    #[must_use]
    pub const fn with_duration_unit_largest(mut self, value: u32) -> Self {
        self.duration_unit_largest = Some(value);
        self
    }
    #[must_use]
    pub const fn with_duration_unit_smallest(mut self, value: u32) -> Self {
        self.duration_unit_smallest = Some(value);
        self
    }
}

/// Prepared canonical write for one control-oriented `FormatStructArchive`.
#[derive(Debug, Clone, Copy)]
pub struct PreparedControlFormatWrite<'source> {
    write: ControlFormatWrite<'source>,
    requirements: RewriteExecutionRequirements,
    verify_options: DecodeOptions,
}

impl<'source> PreparedControlFormatWrite<'source> {
    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        report_from_requirements(self.requirements)
    }

    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_requirements(self.requirements, limits)?;
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| {
                DecodeError::limited(DecodeLimit::Allocation {
                    requested: self.requirements.output_bytes,
                })
            })?;
        emit_control_format(&mut bytes, self.write)?;
        verify_control_format_candidate(&bytes, self.verify_options, self.requirements)?;
        Ok(RewriteOutput {
            bytes,
            report: report_from_requirements(self.requirements),
        })
    }
}

impl PreparedCellSpecWrite {
    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        report_from_requirements(self.requirements)
    }
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, DecodeError> {
        check_requirements(self.requirements, limits)?;
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| {
                DecodeError::limited(DecodeLimit::Allocation {
                    requested: self.requirements.output_bytes,
                })
            })?;
        emit_cell_spec(&mut bytes, self.model_identifier, self.starts_with_first)?;
        verify_cell_spec_candidate(&bytes, self.verify_options, self.requirements)?;
        Ok(RewriteOutput {
            bytes,
            report: report_from_requirements(self.requirements),
        })
    }
}

/// Prepare a canonical popup model payload from borrowed item text.
pub fn prepare_popup_menu_model_write<'items>(
    items: &'items [&'items str],
    options: DecodeOptions,
) -> Result<PreparedPopUpMenuModelWrite<'items>, DecodeError> {
    if items.is_empty() || items.len() > options.max_items {
        return Err(DecodeError::limited(DecodeLimit::Items {
            observed: items.len(),
            maximum: options.max_items,
        }));
    }
    let mut text_bytes = 0usize;
    for text in items {
        validate_text(text, options.max_text_bytes)?;
        text_bytes = text_bytes
            .checked_add(text.len())
            .ok_or_else(DecodeError::invalid)?;
    }
    let output_bytes = popup_model_output_len(items)?;
    let fields = 2usize
        .checked_add(
            items
                .len()
                .checked_mul(9)
                .ok_or_else(DecodeError::invalid)?,
        )
        .ok_or_else(DecodeError::invalid)?;
    let requirements = RewriteExecutionRequirements {
        output_bytes,
        fields,
        work_bytes: popup_model_work_bytes(items)?
            .checked_add(output_bytes)
            .ok_or_else(DecodeError::invalid)?,
        max_depth: 3,
        references: 0,
        items: items.len(),
        text_bytes,
        allocations: 1,
        retained_bytes: output_bytes,
        scratch_bytes: 0,
    };
    check_options(requirements, options)?;
    Ok(PreparedPopUpMenuModelWrite {
        items,
        requirements,
        verify_options: options,
    })
}

/// One-shot canonical popup model encoding wrapper.
pub fn canonical_popup_menu_model(
    items: &[&str],
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_popup_menu_model_write(items, options)?;
    prepared.execute(RewriteExecutionLimits::exact(
        prepared.execution_requirements(),
    ))
}

/// Compatibility spelling for package owners that describe canonical model
/// construction as a rewrite operation.
///
/// This is a new-payload constructor, not a source patch: it intentionally
/// does not accept an existing payload and therefore does not claim to carry
/// unknown fields or deprecated-but-valid source framing into the result.
pub fn rewrite_popup_menu_model(
    items: &[&str],
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    canonical_popup_menu_model(items, options)
}

/// Prepare a canonical popup `CellSpecArchive` payload.
pub fn prepare_cell_spec_write(
    model_identifier: u64,
    starts_with_first: bool,
    options: DecodeOptions,
) -> Result<PreparedCellSpecWrite, DecodeError> {
    if model_identifier == 0 {
        return Err(DecodeError::invalid());
    }
    let output_bytes = cell_spec_output_len(model_identifier)?;
    let requirements = RewriteExecutionRequirements {
        output_bytes,
        fields: 4,
        work_bytes: output_bytes
            .checked_add(1 + encoded_varint_len(model_identifier))
            .and_then(|work| work.checked_add(1 + encoded_varint_len(model_identifier)))
            .and_then(|work| work.checked_add(output_bytes))
            .and_then(|work| work.checked_add(output_bytes))
            .ok_or_else(DecodeError::invalid)?,
        max_depth: 1,
        references: 1,
        items: 0,
        text_bytes: 0,
        allocations: 1,
        retained_bytes: output_bytes,
        scratch_bytes: 0,
    };
    check_options(requirements, options)?;
    Ok(PreparedCellSpecWrite {
        model_identifier,
        starts_with_first,
        requirements,
        verify_options: options,
    })
}

/// One-shot canonical popup cell-spec encoding wrapper.
pub fn canonical_cell_spec(
    model_identifier: u64,
    starts_with_first: bool,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_cell_spec_write(model_identifier, starts_with_first, options)?;
    prepared.execute(RewriteExecutionLimits::exact(
        prepared.execution_requirements(),
    ))
}

/// Compatibility spelling for canonical control-cell spec publication.
///
/// This is likewise creation-only.  Existing `CellSpecArchive` bytes must be
/// retained by the package owner unless a future source-preserving patch API
/// is added; this function never silently drops source unknowns because it
/// never accepts source bytes.
pub fn rewrite_cell_spec(
    model_identifier: u64,
    starts_with_first: bool,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    canonical_cell_spec(model_identifier, starts_with_first, options)
}

/// Prepare a canonical control-cell spec payload.
pub fn prepare_control_cell_spec_write(
    interaction_type: u32,
    range_control_min: Option<f64>,
    range_control_max: Option<f64>,
    range_control_inc: Option<f64>,
    options: DecodeOptions,
) -> Result<PreparedControlCellSpecWrite, DecodeError> {
    validate_control_cell_spec_values(
        interaction_type,
        range_control_min,
        range_control_max,
        range_control_inc,
    )?;
    let range_count = if matches!(
        interaction_type,
        SLIDER_INTERACTION_TYPE | STEPPER_INTERACTION_TYPE | STAR_RATING_INTERACTION_TYPE
    ) {
        3
    } else {
        0
    };
    let output_bytes = control_cell_spec_output_len(
        interaction_type,
        range_control_min,
        range_control_max,
        range_control_inc,
    )?;
    let fields = 1usize
        .checked_add(range_count)
        .ok_or_else(DecodeError::invalid)?;
    let requirements = RewriteExecutionRequirements {
        output_bytes,
        fields,
        work_bytes: output_bytes
            .checked_add(output_bytes)
            .and_then(|work| work.checked_add(output_bytes))
            .ok_or_else(DecodeError::invalid)?,
        max_depth: 0,
        references: 0,
        items: 0,
        text_bytes: 0,
        allocations: 1,
        retained_bytes: output_bytes,
        scratch_bytes: 0,
    };
    check_options(requirements, options)?;
    Ok(PreparedControlCellSpecWrite {
        interaction_type,
        range_control_min,
        range_control_max,
        range_control_inc,
        requirements,
        verify_options: options,
    })
}

/// One-shot canonical control-cell spec encoding wrapper.
pub fn canonical_control_cell_spec(
    interaction_type: u32,
    range_control_min: Option<f64>,
    range_control_max: Option<f64>,
    range_control_inc: Option<f64>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_control_cell_spec_write(
        interaction_type,
        range_control_min,
        range_control_max,
        range_control_inc,
        options,
    )?;
    prepared.execute(RewriteExecutionLimits::exact(
        prepared.execution_requirements(),
    ))
}

/// Compatibility spelling for a canonical control-cell spec constructor.
pub fn rewrite_control_cell_spec(
    interaction_type: u32,
    range_control_min: Option<f64>,
    range_control_max: Option<f64>,
    range_control_inc: Option<f64>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    canonical_control_cell_spec(
        interaction_type,
        range_control_min,
        range_control_max,
        range_control_inc,
        options,
    )
}

/// Prepare a canonical control-oriented format payload with only field 1.
/// This is the compact constructor used by checkbox and star-rating formats.
pub fn prepare_control_format_write(
    format_type: u32,
    options: DecodeOptions,
) -> Result<PreparedControlFormatWrite<'static>, DecodeError> {
    prepare_control_format_write_fields(ControlFormatWrite::new(format_type), options)
}

/// Prepare a canonical display-format payload carrying the supported TSK
/// fields 1--16.  The caller-owned strings are borrowed until execution.
pub fn prepare_control_format_write_fields<'source>(
    write: ControlFormatWrite<'source>,
    options: DecodeOptions,
) -> Result<PreparedControlFormatWrite<'source>, DecodeError> {
    validate_control_format_write(write, options.max_text_bytes)?;
    let output_bytes = control_format_output_len(write)?;
    let fields = control_format_field_count(write);
    let text_bytes = control_format_text_bytes(write)?;
    let requirements = RewriteExecutionRequirements {
        output_bytes,
        fields,
        work_bytes: output_bytes
            .checked_add(output_bytes)
            .ok_or_else(DecodeError::invalid)?,
        max_depth: 0,
        references: 0,
        items: 0,
        text_bytes,
        allocations: 1,
        retained_bytes: output_bytes,
        scratch_bytes: 0,
    };
    check_options(requirements, options)?;
    Ok(PreparedControlFormatWrite {
        write,
        requirements,
        verify_options: options,
    })
}

/// One-shot canonical control-oriented format encoding wrapper.
pub fn canonical_control_format(
    format_type: u32,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_control_format_write(format_type, options)?;
    prepared.execute(RewriteExecutionLimits::exact(
        prepared.execution_requirements(),
    ))
}

/// One-shot canonical display-format writer carrying fields 1--16.
pub fn canonical_control_format_fields(
    write: ControlFormatWrite<'_>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_control_format_write_fields(write, options)?;
    prepared.execute(RewriteExecutionLimits::exact(
        prepared.execution_requirements(),
    ))
}

/// Compatibility spelling for a canonical control-oriented format
/// constructor.
pub fn rewrite_control_format(
    format_type: u32,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    canonical_control_format(format_type, options)
}

/// Compatibility spelling for the full display-format constructor.
pub fn rewrite_control_format_fields(
    write: ControlFormatWrite<'_>,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    canonical_control_format_fields(write, options)
}

fn verify_popup_model_candidate(
    source: &[u8],
    options: DecodeOptions,
    requirements: RewriteExecutionRequirements,
) -> Result<(), DecodeError> {
    let (_, report) = decode_popup_menu_model_with_report(source, options)?;
    let candidate_work = requirements
        .work_bytes
        .checked_sub(requirements.output_bytes)
        .ok_or_else(DecodeError::invalid)?;
    if report.fields != requirements.fields
        || report.work_bytes != candidate_work
        || report.max_depth != requirements.max_depth
        || report.items != requirements.items
        || report.text_bytes != requirements.text_bytes
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn verify_cell_spec_candidate(
    source: &[u8],
    options: DecodeOptions,
    requirements: RewriteExecutionRequirements,
) -> Result<(), DecodeError> {
    let (_, report) = decode_cell_spec_with_report(source, options)?;
    let candidate_work = requirements
        .work_bytes
        .checked_sub(requirements.output_bytes)
        .ok_or_else(DecodeError::invalid)?;
    if report.fields != requirements.fields
        || report.work_bytes != candidate_work
        || report.max_depth != requirements.max_depth
        || report.references != requirements.references
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn verify_control_cell_spec_candidate(
    source: &[u8],
    options: DecodeOptions,
    requirements: RewriteExecutionRequirements,
) -> Result<(), DecodeError> {
    let (_, report) = decode_control_cell_spec_with_report(source, options)?;
    let candidate_work = requirements
        .work_bytes
        .checked_sub(requirements.output_bytes)
        .ok_or_else(DecodeError::invalid)?;
    if report.fields != requirements.fields
        || report.work_bytes != candidate_work
        || report.max_depth != requirements.max_depth
        || report.references != requirements.references
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn verify_control_format_candidate(
    source: &[u8],
    options: DecodeOptions,
    requirements: RewriteExecutionRequirements,
) -> Result<(), DecodeError> {
    let (_, report) = decode_control_format_with_report(source, options)?;
    let candidate_work = requirements
        .work_bytes
        .checked_sub(requirements.output_bytes)
        .ok_or_else(DecodeError::invalid)?;
    if report.fields != requirements.fields
        || report.work_bytes != candidate_work
        || report.max_depth != requirements.max_depth
        || report.text_bytes != requirements.text_bytes
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}
