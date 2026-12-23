use super::{
    APPLICATION_PRESETS_FIELD, Budget, CHART_PRESETS_FIELD, COLOR_PRESETS_FIELD,
    DOCUMENT_STYLESHEET_FIELD, DRAWING_PRESETS_FIELD, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, LEGACY_STYLESHEET_FIELD, NEW_PRESET_UUIDS_FIELD, OLD_PRESET_UUIDS_FIELD,
    TABLE_PRESETS_FIELD, TEXT_PRESETS_FIELD, THEME_IDENTIFIER_FIELD, THEME_SUPER_FIELD,
    ThemeArchiveSnapshot, ThemeExtension, ThemeReferenceSnapshot, account_reference_fields_match,
    account_reference_projection, extension_index, extension_reference_field,
    is_known_base_or_extension, next_field, payload, reference_snapshot, require_wire,
    retained_overflow, scan_fields, size_of, snapshot_extension_payload, str, validate_color,
    validate_options, validate_reference, validate_theme_extension, validate_uuid, work_overflow,
};
use litchi_iwa_protos::buffa_theme_archive_generated::LitchiIwaThemeProjection as projection;

/// Decode a complete theme wrapper into a borrowed source-preserving view.
pub fn decode_theme_archive(
    source: &[u8],
    options: DecodeOptions,
) -> Result<ThemeArchiveSnapshot<'_>, DecodeError> {
    Ok(decode_theme_archive_internal(source, options)?.snapshot)
}

/// Decode a complete theme wrapper and return exact source accounting.
pub fn decode_theme_archive_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(ThemeArchiveSnapshot<'_>, DecodeReport), DecodeError> {
    let decoded = decode_theme_archive_internal(source, options)?;
    Ok((decoded.snapshot, decoded.report))
}

/// Admit an owned copy after a source decode that belongs to the same
/// transaction.
///
/// The borrowed snapshot and the returned copy coexist until the caller drops
/// the snapshot. Charge the copy against the source report before reserving
/// its buffer so work, retained bytes, scratch bytes, and the allocation event
/// share one finite ledger.
pub fn admit_theme_archive_copy(
    source: &[u8],
    report: DecodeReport,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    validate_options(source, options)?;
    if !report.source_token.matches(source) {
        return Err(DecodeError::invalid(
            "theme copy admission report does not belong to source",
        ));
    }
    let mut budget = Budget::new(source, options);
    budget.add_report(report)?;
    budget.charge_work(source.len())?;

    let retained_bytes = source
        .len()
        .checked_add(source.len())
        .ok_or_else(|| retained_overflow(options.max_retained_bytes))?;
    if retained_bytes > options.max_retained_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::RetainedBytes,
            retained_bytes,
            options.max_retained_bytes,
        ));
    }
    if source.len() > options.max_output_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::OutputBytes,
            source.len(),
            options.max_output_bytes,
        ));
    }
    if source.len() > options.max_scratch_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::ScratchBytes,
            source.len(),
            options.max_scratch_bytes,
        ));
    }
    if source.is_empty() {
        return Ok(Vec::new());
    }
    if options.max_allocations < 1 {
        return Err(DecodeError::resource(
            DecodeLimit::Allocations,
            1,
            options.max_allocations,
        ));
    }

    let mut copy = Vec::new();
    copy.try_reserve_exact(source.len())
        .map_err(|_| DecodeError::allocation(source.len()))?;
    copy.extend_from_slice(source);
    Ok(copy)
}

/// Project several native repeated-reference lists under one decode and
/// projection ledger.
///
/// The selector slice and route projection are borrowed from the caller, so
/// selector staging does not allocate before the codec has admitted the
/// source traversal and result vector.
pub fn project_theme_references<T, F>(
    source: &[u8],
    selectors: &[T],
    route: F,
    options: DecodeOptions,
) -> Result<Vec<ThemeReferenceSnapshot>, DecodeError>
where
    T: Copy,
    F: Fn(T) -> (ThemeExtension, u32),
{
    for selector in selectors.iter().copied() {
        let (extension, field_number) = route(selector);
        if !extension_reference_field(extension, field_number) {
            return Err(DecodeError::invalid(format!(
                "field {field_number} is not a TSP.Reference list in this theme extension"
            )));
        }
    }
    let decoded = decode_theme_archive_internal(source, options)?;
    let mut budget = Budget::from_report(options, decoded.report);

    let count = account_reference_projection(
        decoded.snapshot,
        selectors.iter().copied(),
        &route,
        &mut budget,
    )?;
    let repeated_count = account_reference_projection(
        decoded.snapshot,
        selectors.iter().copied(),
        &route,
        &mut budget,
    )?;
    if repeated_count != count {
        return Err(DecodeError::projection());
    }
    // The result loop below reparses each selected extension list while it
    // materializes borrowed snapshots. Charge that replay before reserving
    // the owned result vector; the two cardinality passes above do not make
    // the later iterator free.
    let materialized_count = account_reference_projection(
        decoded.snapshot,
        selectors.iter().copied(),
        &route,
        &mut budget,
    )?;
    if materialized_count != count {
        return Err(DecodeError::projection());
    }
    let projection_bytes = count
        .checked_mul(size_of::<ThemeReferenceSnapshot>())
        .ok_or_else(|| work_overflow(options.max_work_bytes))?;
    budget.charge_work(projection_bytes)?;
    if projection_bytes > options.max_scratch_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::ScratchBytes,
            projection_bytes,
            options.max_scratch_bytes,
        ));
    }
    let retained_bytes = source
        .len()
        .checked_add(projection_bytes)
        .ok_or_else(|| retained_overflow(options.max_retained_bytes))?;
    if retained_bytes > options.max_retained_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::RetainedBytes,
            retained_bytes,
            options.max_retained_bytes,
        ));
    }
    if count == 0 {
        return Ok(Vec::new());
    }
    if options.max_allocations < 1 {
        return Err(DecodeError::resource(
            DecodeLimit::Allocations,
            1,
            options.max_allocations,
        ));
    }

    let mut references = Vec::new();
    references
        .try_reserve_exact(count)
        .map_err(|_| DecodeError::allocation(projection_bytes))?;
    for selector in selectors.iter().copied() {
        let (extension, field_number) = route(selector);
        references.extend(
            decoded
                .snapshot
                .extension_references(extension, field_number),
        );
    }
    if references.len() != count {
        return Err(DecodeError::projection());
    }
    Ok(references)
}

/// Return the first native reference without materializing the selected list.
pub fn first_theme_reference(
    source: &[u8],
    extension: ThemeExtension,
    field_number: u32,
    options: DecodeOptions,
) -> Result<Option<ThemeReferenceSnapshot>, DecodeError> {
    if !extension_reference_field(extension, field_number) {
        return Err(DecodeError::invalid(format!(
            "field {field_number} is not a TSP.Reference list in this theme extension"
        )));
    }
    let decoded = decode_theme_archive_internal(source, options)?;
    let mut budget = Budget::from_report(options, decoded.report);
    let Some(payload) = snapshot_extension_payload(decoded.snapshot, extension) else {
        return Ok(None);
    };
    let mut cursor = 0usize;
    while cursor < payload.len() {
        let field = next_field(payload, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme extension source changed after scan"))?;
        budget.field()?;
        budget.charge_work(field.span.end - field.span.start)?;
        if field.number == field_number {
            budget.charge_work(field.span.payload(payload).len())?;
            return Ok(Some(reference_snapshot(field.span.payload(payload))));
        }
    }
    Ok(None)
}

/// Compare one repeated native reference list while debiting the comparison
/// replay into an existing decode report. Owners that need an exact no-op
/// fast path can pass the returned report into a subsequent rewrite without
/// leaving the `ReferenceFields` walk outside the transaction ledger.
pub fn theme_reference_list_matches_with_report(
    snapshot: ThemeArchiveSnapshot<'_>,
    extension: ThemeExtension,
    field_number: u32,
    references: &[ThemeReferenceSnapshot],
    options: DecodeOptions,
    prior_report: DecodeReport,
) -> Result<(bool, DecodeReport), DecodeError> {
    if !extension_reference_field(extension, field_number) {
        return Err(DecodeError::invalid(format!(
            "field {field_number} is not a TSP.Reference list in this theme extension"
        )));
    }
    validate_options(snapshot.raw(), options)?;
    if !prior_report.source_token.matches(snapshot.raw()) {
        return Err(DecodeError::invalid(
            "theme reference comparison report does not belong to snapshot",
        ));
    }
    let mut budget = Budget::from_report(options, prior_report);
    let matches = account_reference_fields_match(
        snapshot_extension_payload(snapshot, extension),
        field_number,
        references,
        &mut budget,
    )?;
    Ok((matches, budget.decode_report()))
}

/// Iterator over exact encoded unknown fields.
#[derive(Debug, Clone, Copy)]
pub struct RawFields<'source> {
    source: &'source [u8],
    cursor: usize,
    scope: RawFieldScope,
}

impl<'source> RawFields<'source> {
    pub(super) fn new(source: &'source [u8], scope: RawFieldScope) -> Self {
        Self {
            source,
            cursor: 0,
            scope,
        }
    }
}

impl<'source> Iterator for RawFields<'source> {
    type Item = &'source [u8];

    fn next(&mut self) -> Option<Self::Item> {
        while self.cursor < self.source.len() {
            let field = next_field(self.source, &mut self.cursor)?;
            let raw = &self.source[field.span.start..field.span.end];
            let known = match self.scope {
                RawFieldScope::Wrapper => field.number == THEME_SUPER_FIELD,
                RawFieldScope::Base => is_known_base_or_extension(field.number),
            };
            if !known {
                return Some(raw);
            }
        }
        None
    }
}

/// Iterator over repeated length-delimited payloads for one base field.
#[derive(Debug, Clone, Copy)]
pub struct LengthDelimitedFields<'source> {
    source: &'source [u8],
    cursor: usize,
    number: u32,
}

impl<'source> LengthDelimitedFields<'source> {
    pub(super) fn new(source: &'source [u8], number: u32) -> Self {
        Self {
            source,
            cursor: 0,
            number,
        }
    }
}

impl<'source> Iterator for LengthDelimitedFields<'source> {
    type Item = &'source [u8];

    fn next(&mut self) -> Option<Self::Item> {
        while self.cursor < self.source.len() {
            let field = next_field(self.source, &mut self.cursor)?;
            if field.number == self.number && field.wire_type == 2 {
                return Some(&self.source[field.span.payload_start..field.span.payload_end]);
            }
        }
        None
    }
}

/// Iterator over typed TSP references in one selected extension field.
#[derive(Debug, Clone, Copy)]
pub struct ReferenceFields<'source> {
    source: &'source [u8],
    cursor: usize,
    number: u32,
}

impl<'source> ReferenceFields<'source> {
    pub(super) fn new(source: &'source [u8], number: u32) -> Self {
        Self {
            source,
            cursor: 0,
            number,
        }
    }
}

impl Iterator for ReferenceFields<'_> {
    type Item = ThemeReferenceSnapshot;

    fn next(&mut self) -> Option<Self::Item> {
        while self.cursor < self.source.len() {
            let field = next_field(self.source, &mut self.cursor)?;
            if field.number == self.number && field.wire_type == 2 {
                return Some(reference_snapshot(
                    &self.source[field.span.payload_start..field.span.payload_end],
                ));
            }
        }
        None
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum RawFieldScope {
    Wrapper,
    Base,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum FieldPatch<'source> {
    Preserve,
    Clear,
    Replace(&'source [u8]),
    ReferenceList {
        extension: ThemeExtension,
        field_number: u32,
        references: &'source [ThemeReferenceSnapshot],
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Span {
    pub(super) start: usize,
    pub(super) payload_start: usize,
    pub(super) payload_end: usize,
    pub(super) end: usize,
}

impl Span {
    pub(super) fn payload(self, source: &[u8]) -> &[u8] {
        &source[self.payload_start..self.payload_end]
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct WireField {
    pub(super) number: u32,
    pub(super) wire_type: u8,
    pub(super) span: Span,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(super) struct BaseSpans {
    pub(super) legacy: Option<Span>,
    identifier: Option<Span>,
    pub(super) document: Option<Span>,
    pub(super) extensions: [Option<Span>; 5],
}

#[derive(Debug, Clone, Copy)]
pub(super) struct Preflight<'source> {
    pub(super) theme: &'source [u8],
    base: BaseSpans,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct Decoded<'source> {
    pub(super) snapshot: ThemeArchiveSnapshot<'source>,
    pub(super) preflight: Preflight<'source>,
    pub(super) report: DecodeReport,
}

pub(super) fn decode_theme_archive_internal(
    source: &[u8],
    options: DecodeOptions,
) -> Result<Decoded<'_>, DecodeError> {
    validate_options(source, options)?;
    let mut budget = Budget::new(source, options);
    let preflight = preflight_theme(source, &mut budget)?;

    budget.buffa(source.len())?;
    let wrapper: projection::ThemeWrapperLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    if !wrapper.has_super() || wrapper.super_ != preflight.theme {
        return Err(DecodeError::projection());
    }

    budget.buffa(preflight.theme.len())?;
    let theme: projection::ThemeArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(preflight.theme)
        .map_err(DecodeError::from)?;
    if theme.legacy_stylesheet != payload(preflight.theme, preflight.base.legacy)
        || theme.document_stylesheet != payload(preflight.theme, preflight.base.document)
        || theme.theme_identifier
            != preflight.base.identifier.map(|span| {
                str::from_utf8(span.payload(preflight.theme)).expect("validated theme identifier")
            })
        || theme.drawing_presets != payload(preflight.theme, preflight.base.extensions[0])
        || theme.text_presets != payload(preflight.theme, preflight.base.extensions[1])
        || theme.chart_presets != payload(preflight.theme, preflight.base.extensions[2])
        || theme.table_presets != payload(preflight.theme, preflight.base.extensions[3])
        || theme.application_presets != payload(preflight.theme, preflight.base.extensions[4])
    {
        return Err(DecodeError::projection());
    }

    let report = budget.decode_report();
    let snapshot = ThemeArchiveSnapshot {
        source,
        theme: preflight.theme,
        base: preflight.base,
        identifier: preflight.base.identifier.map(|span| {
            str::from_utf8(span.payload(preflight.theme)).expect("validated theme identifier")
        }),
    };
    Ok(Decoded {
        snapshot,
        preflight,
        report,
    })
}

fn preflight_theme<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<Preflight<'source>, DecodeError> {
    let mut theme_span = None;
    scan_fields(source, 1, None, budget, |field| {
        if field.number == THEME_SUPER_FIELD {
            if field.wire_type != 2 {
                return Err(DecodeError::invalid(
                    "iWork theme wrapper field 1 is not length-delimited",
                ));
            }
            if theme_span.replace(field.span).is_some() {
                return Err(DecodeError::duplicate("TSS.ThemeArchive wrapper super"));
            }
        }
        Ok(())
    })?;
    let theme_span = theme_span.ok_or_else(|| {
        DecodeError::invalid("iWork theme wrapper must contain exactly one field 1")
    })?;
    let theme = theme_span.payload(source);
    let base = preflight_base(theme, budget)?;
    Ok(Preflight { theme, base })
}

fn preflight_base(theme: &[u8], budget: &mut Budget) -> Result<BaseSpans, DecodeError> {
    let mut base = BaseSpans::default();
    scan_fields(theme, 2, None, budget, |field| {
        match field.number {
            LEGACY_STYLESHEET_FIELD => {
                require_wire(field, 2, "TSS.ThemeArchive.legacy_stylesheet")?;
                if base.legacy.replace(field.span).is_some() {
                    return Err(DecodeError::duplicate("TSS.ThemeArchive.legacy_stylesheet"));
                }
            },
            THEME_IDENTIFIER_FIELD => {
                require_wire(field, 2, "TSS.ThemeArchive.theme_identifier")?;
                if base.identifier.replace(field.span).is_some() {
                    return Err(DecodeError::duplicate("TSS.ThemeArchive.theme_identifier"));
                }
                let payload = &theme[field.span.payload_start..field.span.payload_end];
                str::from_utf8(payload).map_err(|_| {
                    DecodeError::invalid("TSS.ThemeArchive.theme_identifier is not UTF-8")
                })?;
            },
            DOCUMENT_STYLESHEET_FIELD => {
                require_wire(field, 2, "TSS.ThemeArchive.document_stylesheet")?;
                if base.document.replace(field.span).is_some() {
                    return Err(DecodeError::duplicate(
                        "TSS.ThemeArchive.document_stylesheet",
                    ));
                }
            },
            OLD_PRESET_UUIDS_FIELD | NEW_PRESET_UUIDS_FIELD => {
                require_wire(field, 2, "TSS.ThemeArchive preset-replacement UUID")?;
            },
            COLOR_PRESETS_FIELD => {
                require_wire(field, 2, "TSS.ThemeArchive.color_presets")?;
            },
            DRAWING_PRESETS_FIELD
            | TEXT_PRESETS_FIELD
            | CHART_PRESETS_FIELD
            | TABLE_PRESETS_FIELD
            | APPLICATION_PRESETS_FIELD => {
                require_wire(field, 2, "TSS.ThemeArchive extension")?;
                let index = extension_index(field.number).expect("known extension");
                if base.extensions[index].replace(field.span).is_some() {
                    return Err(DecodeError::duplicate(format!(
                        "TSS.ThemeArchive extension field {}",
                        field.number
                    )));
                }
            },
            _ => {},
        }
        Ok(())
    })?;

    let mut cursor = 0usize;
    while cursor < theme.len() {
        let field = next_field(theme, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme source changed after preflight"))?;
        let payload = &theme[field.span.payload_start..field.span.payload_end];
        match field.number {
            LEGACY_STYLESHEET_FIELD => validate_reference(payload, 3, budget)?,
            DOCUMENT_STYLESHEET_FIELD => validate_reference(payload, 3, budget)?,
            OLD_PRESET_UUIDS_FIELD | NEW_PRESET_UUIDS_FIELD => validate_uuid(payload, 3, budget)?,
            COLOR_PRESETS_FIELD => validate_color(payload, 3, budget)?,
            DRAWING_PRESETS_FIELD
            | TEXT_PRESETS_FIELD
            | CHART_PRESETS_FIELD
            | TABLE_PRESETS_FIELD
            | APPLICATION_PRESETS_FIELD => {
                validate_theme_extension(payload, field.number, 3, budget)?;
            },
            _ => {},
        }
    }
    Ok(base)
}
