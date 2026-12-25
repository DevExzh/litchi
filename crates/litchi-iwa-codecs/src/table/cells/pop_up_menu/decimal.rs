use super::{
    Budget, BuffaDecodeOptions, DecodeError, DecodeLimit, DecodeOptions, DecodeReport,
    MAX_FIELD_NUMBER, MAX_NUMBER_DECIMAL_PLACES, NATIVE_AUTOMATIC_DECIMAL_PLACES,
    NATIVE_NUMBER_FORMAT_TYPE, NATIVE_PERCENTAGE_FORMAT_TYPE, NATIVE_SCIENTIFIC_FORMAT_TYPE,
    NATIVE_SCIENTIFIC_NEGATIVE_STYLE, NATIVE_SCIENTIFIC_SHOW_THOUSANDS_SEPARATOR,
    NUMBER_FORMAT_DECIMAL_PLACES_FIELD, NUMBER_FORMAT_MAX_KNOWN_FIELD,
    NUMBER_FORMAT_NEGATIVE_STYLE_FIELD, NUMBER_FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
    NUMBER_FORMAT_TYPE_FIELD, RewriteExecutionLimits, RewriteExecutionRequirements, RewriteOutput,
    check_options, check_requirements, emit_varint_field, encoded_varint_len, read_varint,
    read_varint_relaxed, report_from_requirements,
};
use litchi_iwa_protos::buffa_numbers_table_cell_pop_up_menu_generated::LitchiIwaNumbersTableCellPopUpMenuProjection as projection;

/// Borrowed semantic facts for a strict plain Number or Percentage
/// `FormatStructArchive`.
///
/// The complete source payload remains available through [`Self::raw`].
/// Unknown extension fields and groups are never decoded into owned storage
/// and are copied byte-for-byte by [`rewrite_number_format`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct NumberFormatSnapshot<'source> {
    source: &'source [u8],
    format_type: u32,
    decimal_places: u32,
    negative_style: u32,
    show_thousands_separator: bool,
}

impl<'source> NumberFormatSnapshot<'source> {
    /// Borrow the original wire payload.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    /// Return the native format discriminator (`256` for Number, `258` for
    /// Percentage).
    #[must_use]
    pub const fn format_type(self) -> u32 {
        self.format_type
    }

    /// Return `253` for automatic places, otherwise a fixed value in `0..=30`.
    #[must_use]
    pub const fn decimal_places(self) -> u32 {
        self.decimal_places
    }

    /// Return the native negative-number style (`0..=3`).
    #[must_use]
    pub const fn negative_style(self) -> u32 {
        self.negative_style
    }

    /// Whether the thousands separator is displayed.
    #[must_use]
    pub const fn show_thousands_separator(self) -> bool {
        self.show_thousands_separator
    }
}

/// Owned scalar values accepted by the plain Number or Percentage format
/// writer.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct NumberFormatWrite {
    decimal_places: u32,
    negative_style: u32,
    show_thousands_separator: bool,
}

impl NumberFormatWrite {
    /// Construct a native plain-number format update.
    #[must_use]
    pub const fn new(
        decimal_places: u32,
        negative_style: u32,
        show_thousands_separator: bool,
    ) -> Self {
        Self {
            decimal_places,
            negative_style,
            show_thousands_separator,
        }
    }

    /// Copy the four semantic values from a decoded snapshot.
    #[must_use]
    pub const fn from_snapshot(snapshot: NumberFormatSnapshot<'_>) -> Self {
        Self::new(
            snapshot.decimal_places,
            snapshot.negative_style,
            snapshot.show_thousands_separator,
        )
    }

    /// Return the native decimal-place discriminator/value.
    #[must_use]
    pub const fn decimal_places(self) -> u32 {
        self.decimal_places
    }

    /// Return the native negative-number style.
    #[must_use]
    pub const fn negative_style(self) -> u32 {
        self.negative_style
    }

    /// Return the thousands-separator setting.
    #[must_use]
    pub const fn show_thousands_separator(self) -> bool {
        self.show_thousands_separator
    }

    /// Replace the decimal-place discriminator/value.
    #[must_use]
    pub const fn with_decimal_places(mut self, value: u32) -> Self {
        self.decimal_places = value;
        self
    }

    /// Replace the native negative-number style.
    #[must_use]
    pub const fn with_negative_style(mut self, value: u32) -> Self {
        self.negative_style = value;
        self
    }

    /// Replace the thousands-separator setting.
    #[must_use]
    pub const fn with_show_thousands_separator(mut self, value: bool) -> Self {
        self.show_thousands_separator = value;
        self
    }
}

/// Strictly decode one plain-number `FormatStructArchive`.
pub fn decode_number_format(
    source: &[u8],
    options: DecodeOptions,
) -> Result<NumberFormatSnapshot<'_>, DecodeError> {
    decode_decimal_format(source, NATIVE_NUMBER_FORMAT_TYPE, options)
}

/// Strictly decode one plain-number format and return measured wire usage.
pub fn decode_number_format_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(NumberFormatSnapshot<'_>, DecodeReport), DecodeError> {
    decode_decimal_format_with_report(source, NATIVE_NUMBER_FORMAT_TYPE, options)
}

pub(crate) fn decode_decimal_format(
    source: &[u8],
    format_type: u32,
    options: DecodeOptions,
) -> Result<NumberFormatSnapshot<'_>, DecodeError> {
    Ok(decode_decimal_format_with_report(source, format_type, options)?.0)
}

pub(crate) fn decode_decimal_format_with_report(
    source: &[u8],
    format_type: u32,
    options: DecodeOptions,
) -> Result<(NumberFormatSnapshot<'_>, DecodeReport), DecodeError> {
    let (snapshot, _layout, report) = scan_decimal_format(source, format_type, options)?;
    Ok((snapshot, report))
}

/// Prepare a source-preserving plain-number format rewrite.
///
/// Preparation performs the complete strict source preflight, records exact
/// output/work requirements, and allocates no candidate bytes.  Execution
/// must be supplied finite caller-owned limits and performs a strict
/// read-back before publishing the candidate.
pub fn prepare_number_format_rewrite<'source>(
    source: &'source [u8],
    write: NumberFormatWrite,
    options: DecodeOptions,
) -> Result<PreparedNumberFormatRewrite<'source>, DecodeError> {
    prepare_decimal_format_rewrite(source, write, NATIVE_NUMBER_FORMAT_TYPE, options)
}

pub(crate) fn prepare_decimal_format_rewrite<'source>(
    source: &'source [u8],
    write: NumberFormatWrite,
    format_type: u32,
    options: DecodeOptions,
) -> Result<PreparedNumberFormatRewrite<'source>, DecodeError> {
    validate_decimal_format_write(write, format_type)?;
    let (_snapshot, layout, source_report) = scan_decimal_format(source, format_type, options)?;
    let output_bytes = decimal_format_rewrite_output_len(source, layout, write, format_type)?;
    let candidate_work = output_bytes
        .checked_mul(2)
        .ok_or_else(DecodeError::invalid)?;
    let fields = layout
        .fields
        .checked_mul(2)
        .ok_or_else(DecodeError::invalid)?;
    let work_bytes = source_report
        .work_bytes()
        .checked_add(output_bytes)
        .and_then(|work| work.checked_add(candidate_work))
        .ok_or_else(DecodeError::invalid)?;
    let retained_bytes = source
        .len()
        .checked_add(output_bytes)
        .ok_or_else(DecodeError::invalid)?;
    let requirements = RewriteExecutionRequirements {
        output_bytes,
        fields,
        work_bytes,
        max_depth: layout.max_depth,
        references: 0,
        items: 0,
        text_bytes: 0,
        allocations: 1,
        retained_bytes,
        scratch_bytes: 0,
    };
    check_options(requirements, options)?;
    Ok(PreparedNumberFormatRewrite {
        source,
        layout,
        write,
        format_type,
        requirements,
        verify_options: options,
    })
}

/// Rewrite one plain-number format while preserving unknown source fields.
pub fn rewrite_number_format(
    source: &[u8],
    write: NumberFormatWrite,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    rewrite_decimal_format(source, write, NATIVE_NUMBER_FORMAT_TYPE, options)
}

pub(crate) fn rewrite_decimal_format(
    source: &[u8],
    write: NumberFormatWrite,
    format_type: u32,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_decimal_format_rewrite(source, write, format_type, options)?;
    prepared.execute(RewriteExecutionLimits::exact(
        prepared.execution_requirements(),
    ))
}

/// Compatibility spelling for the table-cell format route.
pub use rewrite_number_format as rewrite_table_cell_number_format;

/// Prepared source-preserving plain-number rewrite.
#[derive(Debug, Clone, Copy)]
pub struct PreparedNumberFormatRewrite<'source> {
    source: &'source [u8],
    layout: DecimalFormatLayout,
    write: NumberFormatWrite,
    format_type: u32,
    requirements: RewriteExecutionRequirements,
    verify_options: DecodeOptions,
}

impl PreparedNumberFormatRewrite<'_> {
    /// Return the measured requirements that execution must be allowed.
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Return a report-shaped view of the prepared operation.
    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        report_from_requirements(self.requirements)
    }

    /// Emit, strictly read back, and publish the source-preserving candidate.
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
        emit_decimal_format_rewrite(
            &mut bytes,
            self.source,
            self.layout,
            self.write,
            self.format_type,
        )?;
        if bytes.len() != self.requirements.output_bytes {
            return Err(DecodeError::invalid());
        }
        verify_decimal_format_candidate(
            &bytes,
            self.write,
            self.format_type,
            self.verify_options,
            self.layout,
        )?;
        Ok(RewriteOutput {
            bytes,
            report: report_from_requirements(self.requirements),
        })
    }
}

/// Prepare a canonical plain-number format payload for a new list entry.
///
/// Unlike [`prepare_number_format_rewrite`], this constructor has no source
/// payload and therefore has no unknown fields to preserve.  It is intended
/// for a storage append where the format entry did not previously exist.
pub fn prepare_number_format_write(
    write: NumberFormatWrite,
    options: DecodeOptions,
) -> Result<PreparedNumberFormatWrite, DecodeError> {
    prepare_decimal_format_write(write, NATIVE_NUMBER_FORMAT_TYPE, options)
}

pub(crate) fn prepare_decimal_format_write(
    write: NumberFormatWrite,
    format_type: u32,
    options: DecodeOptions,
) -> Result<PreparedNumberFormatWrite, DecodeError> {
    validate_decimal_format_write(write, format_type)?;
    let output_bytes = decimal_format_canonical_output_len(write, format_type)?;
    let requirements = RewriteExecutionRequirements {
        output_bytes,
        fields: 4,
        work_bytes: output_bytes
            .checked_mul(3)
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
    Ok(PreparedNumberFormatWrite {
        write,
        format_type,
        requirements,
        verify_options: options,
    })
}

/// Prepare a canonical format append under the more explicit append spelling.
pub use prepare_number_format_write as prepare_number_format_append;

/// Encode a canonical plain-number format payload for a new list entry.
pub fn canonical_number_format(
    write: NumberFormatWrite,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    canonical_decimal_format(write, NATIVE_NUMBER_FORMAT_TYPE, options)
}

pub(crate) fn canonical_decimal_format(
    write: NumberFormatWrite,
    format_type: u32,
    options: DecodeOptions,
) -> Result<RewriteOutput, DecodeError> {
    let prepared = prepare_decimal_format_write(write, format_type, options)?;
    prepared.execute(RewriteExecutionLimits::exact(
        prepared.execution_requirements(),
    ))
}

/// Prepared canonical plain-number format append.
#[derive(Debug, Clone, Copy)]
pub struct PreparedNumberFormatWrite {
    write: NumberFormatWrite,
    format_type: u32,
    requirements: RewriteExecutionRequirements,
    verify_options: DecodeOptions,
}

impl PreparedNumberFormatWrite {
    /// Return the finite measured requirements for execution.
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Return a report-shaped view of the prepared operation.
    #[must_use]
    pub fn prepare_report(self) -> DecodeReport {
        report_from_requirements(self.requirements)
    }

    /// Emit and strictly read back a canonical format payload.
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
        emit_decimal_format_canonical(&mut bytes, self.write, self.format_type)?;
        if bytes.len() != self.requirements.output_bytes {
            return Err(DecodeError::invalid());
        }
        let layout = DecimalFormatLayout {
            fields: 4,
            max_depth: 0,
            spans: [None, None, None, None],
        };
        verify_decimal_format_candidate(
            &bytes,
            self.write,
            self.format_type,
            self.verify_options,
            layout,
        )?;
        Ok(RewriteOutput {
            bytes,
            report: report_from_requirements(self.requirements),
        })
    }
}

#[derive(Debug, Clone, Copy)]
struct DecimalFieldSpan {
    number: u32,
    start: usize,
    end: usize,
}

#[derive(Debug, Clone, Copy)]
struct DecimalFormatLayout {
    fields: usize,
    max_depth: u32,
    spans: [Option<DecimalFieldSpan>; 4],
}

#[derive(Debug, Clone, Copy)]
struct DecimalFormatScanState {
    format_type: Option<u32>,
    decimal_places: Option<u32>,
    negative_style: Option<u32>,
    show_thousands_separator: Option<bool>,
    spans: [Option<DecimalFieldSpan>; 4],
}

impl DecimalFormatScanState {
    const fn new() -> Self {
        Self {
            format_type: None,
            decimal_places: None,
            negative_style: None,
            show_thousands_separator: None,
            spans: [None, None, None, None],
        }
    }
}

fn scan_decimal_format<'source>(
    source: &'source [u8],
    expected_format_type: u32,
    options: DecodeOptions,
) -> Result<
    (
        NumberFormatSnapshot<'source>,
        DecimalFormatLayout,
        DecodeReport,
    ),
    DecodeError,
> {
    validate_decimal_format_type(expected_format_type)?;
    let mut budget = Budget::new(source, options)?;
    let mut state = DecimalFormatScanState::new();
    let end = scan_decimal_message(source, 0, 0, None, &mut budget, &mut state)?;
    if end != source.len() {
        return Err(DecodeError::invalid());
    }
    let format_type = state.format_type.ok_or_else(DecodeError::invalid)?;
    let decimal_places = state.decimal_places.ok_or_else(DecodeError::invalid)?;
    let negative_style = state.negative_style.ok_or_else(DecodeError::invalid)?;
    let show_thousands_separator = state
        .show_thousands_separator
        .ok_or_else(DecodeError::invalid)?;
    if format_type != expected_format_type
        || (decimal_places != NATIVE_AUTOMATIC_DECIMAL_PLACES
            && decimal_places > MAX_NUMBER_DECIMAL_PLACES)
        || negative_style > 3
        || (expected_format_type == NATIVE_SCIENTIFIC_FORMAT_TYPE
            && (decimal_places == NATIVE_AUTOMATIC_DECIMAL_PLACES
                || negative_style != NATIVE_SCIENTIFIC_NEGATIVE_STYLE
                || show_thousands_separator != NATIVE_SCIENTIFIC_SHOW_THOUSANDS_SEPARATOR))
    {
        return Err(DecodeError::invalid());
    }

    let snapshot = NumberFormatSnapshot {
        source,
        format_type,
        decimal_places,
        negative_style,
        show_thousands_separator,
    };
    buffa_number_format_parity(source, snapshot, &mut budget)?;
    let report = budget.finish(0);
    let layout = DecimalFormatLayout {
        fields: report.fields(),
        max_depth: report.max_depth(),
        spans: state.spans,
    };
    Ok((snapshot, layout, report))
}

fn buffa_number_format_parity(
    source: &[u8],
    snapshot: NumberFormatSnapshot<'_>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let options = budget.options;
    let view: projection::FormatStructArchiveLazyView<'_> = BuffaDecodeOptions::new()
        .with_max_message_size(options.max_message_bytes)
        .with_unknown_field_limit(options.max_fields)
        .with_element_memory_limit(crate::lazy_view_element_memory_limit(
            options.max_message_bytes,
        ))
        .with_recursion_limit(options.recursion_limit)
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::invalid())?;
    if view.format_type != Some(snapshot.format_type)
        || view.decimal_places != Some(snapshot.decimal_places)
        || view.negative_style != Some(snapshot.negative_style)
        || view.show_thousands_separator != Some(snapshot.show_thousands_separator)
    {
        return Err(DecodeError::invalid());
    }
    budget.work(source.len())?;
    Ok(())
}

fn scan_decimal_message(
    source: &[u8],
    mut cursor: usize,
    depth: u32,
    end_group: Option<u32>,
    budget: &mut Budget,
    state: &mut DecimalFormatScanState,
) -> Result<usize, DecodeError> {
    while cursor < source.len() {
        let start = cursor;
        let (key, key_len) = read_varint(source, cursor)?;
        let number = u32::try_from(key >> 3).map_err(|_| DecodeError::invalid())?;
        let wire = u8::try_from(key & 7).map_err(|_| DecodeError::invalid())?;
        if number == 0 || number > MAX_FIELD_NUMBER {
            return Err(DecodeError::invalid());
        }
        cursor = cursor
            .checked_add(key_len)
            .ok_or_else(DecodeError::invalid)?;
        if wire == 4 {
            if end_group != Some(number) {
                return Err(DecodeError::invalid());
            }
            budget.field(
                cursor.checked_sub(start).ok_or_else(DecodeError::invalid)?,
                depth,
            )?;
            return Ok(cursor);
        }
        let start_tag_end = cursor;
        match wire {
            0 => {
                let value_len = if depth == 0 && number_format_slot(number).is_some() {
                    read_varint(source, cursor)?.1
                } else {
                    // Unknown scalar values remain source-authoritative. The
                    // field key is canonical, while an overlong value spelling
                    // is retained byte-for-byte instead of normalized.
                    read_varint_relaxed(source, cursor)?.1
                };
                cursor = cursor
                    .checked_add(value_len)
                    .ok_or_else(DecodeError::invalid)?;
            },
            1 => {
                cursor = cursor.checked_add(8).ok_or_else(DecodeError::invalid)?;
                if cursor > source.len() {
                    return Err(DecodeError::invalid());
                }
            },
            2 => {
                let (length, length_len) = read_varint(source, cursor)?;
                cursor = cursor
                    .checked_add(length_len)
                    .ok_or_else(DecodeError::invalid)?;
                let length = usize::try_from(length).map_err(|_| DecodeError::invalid())?;
                cursor = cursor
                    .checked_add(length)
                    .ok_or_else(DecodeError::invalid)?;
                if cursor > source.len() {
                    return Err(DecodeError::invalid());
                }
            },
            3 => {
                if depth >= budget.options.recursion_limit {
                    return Err(DecodeError::limited(DecodeLimit::Nesting {
                        observed: depth.saturating_add(1),
                        maximum: budget.options.recursion_limit,
                    }));
                }
                cursor = scan_decimal_message(
                    source,
                    cursor,
                    depth.saturating_add(1),
                    Some(number),
                    budget,
                    state,
                )?;
            },
            5 => {
                cursor = cursor.checked_add(4).ok_or_else(DecodeError::invalid)?;
                if cursor > source.len() {
                    return Err(DecodeError::invalid());
                }
            },
            _ => return Err(DecodeError::invalid()),
        }
        // A group start is one wire record (its key) followed by nested
        // records.  Charge each byte exactly once: nested records account for
        // the group body, while this record accounts only for its start tag.
        let record_len = if wire == 3 {
            start_tag_end
                .checked_sub(start)
                .ok_or_else(DecodeError::invalid)?
        } else {
            cursor.checked_sub(start).ok_or_else(DecodeError::invalid)?
        };
        budget.field(record_len, depth)?;
        if depth == 0 {
            inspect_decimal_root_field(source, start, cursor, number, wire, state)?;
        }
    }
    if end_group.is_some() {
        return Err(DecodeError::invalid());
    }
    Ok(cursor)
}

fn inspect_decimal_root_field(
    source: &[u8],
    start: usize,
    end: usize,
    number: u32,
    wire: u8,
    state: &mut DecimalFormatScanState,
) -> Result<(), DecodeError> {
    let Some(slot) = number_format_slot(number) else {
        // Fields 3..45 are known `FormatStructArchive` fields with a
        // different shape/meaning.  Treating one as opaque would let a
        // caller accidentally publish a non-number format through this API.
        if number <= NUMBER_FORMAT_MAX_KNOWN_FIELD {
            return Err(DecodeError::invalid());
        }
        return Ok(());
    };
    if wire != 0 || state.spans[slot].is_some() {
        return Err(DecodeError::invalid());
    }
    let (_, key_len) = read_varint(source, start)?;
    let value_offset = start
        .checked_add(key_len)
        .ok_or_else(DecodeError::invalid)?;
    let (value, _) = read_varint(source, value_offset)?;
    let span = DecimalFieldSpan { number, start, end };
    state.spans[slot] = Some(span);
    match number {
        NUMBER_FORMAT_TYPE_FIELD => {
            state.format_type = Some(u32::try_from(value).map_err(|_| DecodeError::invalid())?)
        },
        NUMBER_FORMAT_DECIMAL_PLACES_FIELD => {
            state.decimal_places = Some(u32::try_from(value).map_err(|_| DecodeError::invalid())?)
        },
        NUMBER_FORMAT_NEGATIVE_STYLE_FIELD => {
            state.negative_style = Some(u32::try_from(value).map_err(|_| DecodeError::invalid())?)
        },
        NUMBER_FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD => {
            if value > 1 {
                return Err(DecodeError::invalid());
            }
            state.show_thousands_separator = Some(value != 0);
        },
        _ => unreachable!("number format slot covers all selected fields"),
    }
    Ok(())
}

const fn number_format_slot(number: u32) -> Option<usize> {
    match number {
        NUMBER_FORMAT_TYPE_FIELD => Some(0),
        NUMBER_FORMAT_DECIMAL_PLACES_FIELD => Some(1),
        NUMBER_FORMAT_NEGATIVE_STYLE_FIELD => Some(2),
        NUMBER_FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD => Some(3),
        _ => None,
    }
}

fn validate_decimal_format_type(format_type: u32) -> Result<(), DecodeError> {
    if matches!(
        format_type,
        NATIVE_NUMBER_FORMAT_TYPE | NATIVE_PERCENTAGE_FORMAT_TYPE | NATIVE_SCIENTIFIC_FORMAT_TYPE
    ) {
        Ok(())
    } else {
        Err(DecodeError::invalid())
    }
}

fn validate_decimal_format_write(
    write: NumberFormatWrite,
    format_type: u32,
) -> Result<(), DecodeError> {
    validate_decimal_format_type(format_type)?;
    if (write.decimal_places != NATIVE_AUTOMATIC_DECIMAL_PLACES
        && write.decimal_places > MAX_NUMBER_DECIMAL_PLACES)
        || write.negative_style > 3
        || (format_type == NATIVE_SCIENTIFIC_FORMAT_TYPE
            && (write.decimal_places == NATIVE_AUTOMATIC_DECIMAL_PLACES
                || write.negative_style != NATIVE_SCIENTIFIC_NEGATIVE_STYLE
                || write.show_thousands_separator != NATIVE_SCIENTIFIC_SHOW_THOUSANDS_SEPARATOR))
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

pub(super) fn number_format_field_len(number: u32, value: u64) -> Result<usize, DecodeError> {
    encoded_varint_len(u64::from(number) << 3)
        .checked_add(encoded_varint_len(value))
        .ok_or_else(DecodeError::invalid)
}

fn decimal_format_rewrite_output_len(
    source: &[u8],
    layout: DecimalFormatLayout,
    write: NumberFormatWrite,
    format_type: u32,
) -> Result<usize, DecodeError> {
    let mut old = 0usize;
    for span in layout.spans.into_iter() {
        let span = span.ok_or_else(DecodeError::invalid)?;
        old = old
            .checked_add(
                span.end
                    .checked_sub(span.start)
                    .ok_or_else(DecodeError::invalid)?,
            )
            .ok_or_else(DecodeError::invalid)?;
    }
    let new = decimal_format_canonical_output_len(write, format_type)?;
    source
        .len()
        .checked_sub(old)
        .and_then(|length| length.checked_add(new))
        .ok_or_else(DecodeError::invalid)
}

fn decimal_format_canonical_output_len(
    write: NumberFormatWrite,
    format_type: u32,
) -> Result<usize, DecodeError> {
    validate_decimal_format_type(format_type)?;
    let type_len = number_format_field_len(NUMBER_FORMAT_TYPE_FIELD, u64::from(format_type))?;
    let decimal_len = number_format_field_len(
        NUMBER_FORMAT_DECIMAL_PLACES_FIELD,
        u64::from(write.decimal_places),
    )?;
    let negative_len = number_format_field_len(
        NUMBER_FORMAT_NEGATIVE_STYLE_FIELD,
        u64::from(write.negative_style),
    )?;
    let thousands_len = number_format_field_len(
        NUMBER_FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
        u64::from(write.show_thousands_separator),
    )?;
    type_len
        .checked_add(decimal_len)
        .and_then(|length| length.checked_add(negative_len))
        .and_then(|length| length.checked_add(thousands_len))
        .ok_or_else(DecodeError::invalid)
}

fn emit_decimal_format_canonical(
    output: &mut Vec<u8>,
    write: NumberFormatWrite,
    format_type: u32,
) -> Result<(), DecodeError> {
    validate_decimal_format_type(format_type)?;
    emit_varint_field(output, NUMBER_FORMAT_TYPE_FIELD, u64::from(format_type))?;
    emit_varint_field(
        output,
        NUMBER_FORMAT_DECIMAL_PLACES_FIELD,
        u64::from(write.decimal_places),
    )?;
    emit_varint_field(
        output,
        NUMBER_FORMAT_NEGATIVE_STYLE_FIELD,
        u64::from(write.negative_style),
    )?;
    emit_varint_field(
        output,
        NUMBER_FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD,
        u64::from(write.show_thousands_separator),
    )?;
    Ok(())
}

fn emit_decimal_format_rewrite(
    output: &mut Vec<u8>,
    source: &[u8],
    layout: DecimalFormatLayout,
    write: NumberFormatWrite,
    format_type: u32,
) -> Result<(), DecodeError> {
    validate_decimal_format_type(format_type)?;
    let mut ordered = [
        layout.spans[0].ok_or_else(DecodeError::invalid)?,
        layout.spans[1].ok_or_else(DecodeError::invalid)?,
        layout.spans[2].ok_or_else(DecodeError::invalid)?,
        layout.spans[3].ok_or_else(DecodeError::invalid)?,
    ];
    for index in 1..ordered.len() {
        let mut cursor = index;
        while cursor > 0 && ordered[cursor].start < ordered[cursor - 1].start {
            ordered.swap(cursor, cursor - 1);
            cursor -= 1;
        }
    }
    let mut source_offset = 0usize;
    for span in ordered {
        output.extend_from_slice(
            source
                .get(source_offset..span.start)
                .ok_or_else(DecodeError::invalid)?,
        );
        let value = match span.number {
            NUMBER_FORMAT_TYPE_FIELD => u64::from(format_type),
            NUMBER_FORMAT_DECIMAL_PLACES_FIELD => u64::from(write.decimal_places),
            NUMBER_FORMAT_NEGATIVE_STYLE_FIELD => u64::from(write.negative_style),
            NUMBER_FORMAT_SHOW_THOUSANDS_SEPARATOR_FIELD => {
                u64::from(write.show_thousands_separator)
            },
            _ => return Err(DecodeError::invalid()),
        };
        emit_varint_field(output, span.number, value)?;
        source_offset = span.end;
    }
    output.extend_from_slice(
        source
            .get(source_offset..)
            .ok_or_else(DecodeError::invalid)?,
    );
    Ok(())
}

fn verify_decimal_format_candidate(
    source: &[u8],
    write: NumberFormatWrite,
    format_type: u32,
    options: DecodeOptions,
    layout: DecimalFormatLayout,
) -> Result<(), DecodeError> {
    let (snapshot, report) = decode_decimal_format_with_report(source, format_type, options)?;
    let expected_work = source
        .len()
        .checked_mul(2)
        .ok_or_else(DecodeError::invalid)?;
    if report.fields() != layout.fields
        || report.work_bytes() != expected_work
        || report.max_depth() != layout.max_depth
        || NumberFormatWrite::from_snapshot(snapshot) != write
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}
