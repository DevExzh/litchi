//! Strict generated-free Buffa projections for Pages section settings.
//!
//! The established pagination decoder still projects only
//! `TP.SectionArchive` fields 20--22. The aggregate decoder independently
//! validates fields 17--26, 28, and 29 before a hidden lazy view borrows the
//! optional name and graph references. Callers retain and rewrite the original
//! payload; this module never owns or re-encodes unrelated section fields.

use std::{fmt, num::NonZeroU64};

use buffa::DecodeOptions as BuffaDecodeOptions;

use litchi_iwa_protos::buffa_pages_section_generated::LitchiIwaProjection as projection;

/// Finite limits established by the caller's strict wire preflight.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    max_name_bytes: usize,
    recursion_limit: u32,
}

impl DecodeOptions {
    /// Build an explicit finite profile for one preflighted section payload.
    #[must_use]
    pub const fn new(max_message_bytes: usize, recursion_limit: u32) -> Self {
        Self {
            max_message_bytes,
            max_fields: usize::MAX,
            max_work_bytes: usize::MAX,
            max_name_bytes: max_message_bytes,
            recursion_limit,
        }
    }

    /// Restrict the total number of encoded fields visited by strict routing.
    #[must_use]
    pub const fn with_max_fields(mut self, maximum: usize) -> Self {
        self.max_fields = maximum;
        self
    }

    /// Restrict aggregate strict-routing plus Buffa traversal work.
    #[must_use]
    pub const fn with_max_work_bytes(mut self, maximum: usize) -> Self {
        self.max_work_bytes = maximum;
        self
    }

    /// Restrict bytes in the one optional borrowed section name.
    #[must_use]
    pub const fn with_max_name_bytes(mut self, maximum: usize) -> Self {
        self.max_name_bytes = maximum;
        self
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(0)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Borrow-free scalar result of the hidden Pages projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct PaginationSnapshot {
    /// Optional native section-start discriminant.
    pub section_start_kind: Option<u32>,
    /// Optional native page-numbering discriminant.
    pub section_page_number_kind: Option<u32>,
    /// Optional native first page number.
    pub section_page_number_start: Option<u32>,
}

/// Borrow-free native reference facts projected from one section envelope.
///
/// The source payload remains authoritative: this value is only a checked
/// read view used by the Pages editor to route the reachable section graph.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SectionReferenceSnapshot {
    identifier: NonZeroU64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

impl SectionReferenceSnapshot {
    /// Non-zero native object identifier.
    #[must_use]
    pub const fn identifier(self) -> NonZeroU64 {
        self.identifier
    }

    /// Optional deprecated native object-type hint.
    #[must_use]
    pub const fn deprecated_type(self) -> Option<i32> {
        self.deprecated_type
    }

    /// Optional deprecated external-reference flag.
    #[must_use]
    pub const fn deprecated_is_external(self) -> Option<bool> {
        self.deprecated_is_external
    }
}

/// A finite resource rejected by strict aggregate section routing.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// The payload or configured Buffa message ceiling is too large.
    Bytes { observed: usize, maximum: usize },
    /// Encoded field records exceed the finite traversal ceiling.
    Fields { observed: usize, maximum: usize },
    /// Strict plus Buffa traversal work exceeds its finite ceiling.
    Work { observed: usize, maximum: usize },
    /// Configured or traversed protobuf nesting exceeds its finite ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// The optional borrowed section name exceeds its finite byte ceiling.
    NameBytes { observed: usize, maximum: usize },
}

/// Failure from a hidden Pages section projection decoder.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Pagination(buffa::DecodeError),
    Invalid,
    Limited(DecodeLimit),
}

impl DecodeError {
    /// Return the exact observation for a finite aggregate limit failure.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match &self.kind {
            DecodeErrorKind::Limited(limit) => Some(*limit),
            DecodeErrorKind::Pagination(_) | DecodeErrorKind::Invalid => None,
        }
    }

    const fn invalid() -> Self {
        Self {
            kind: DecodeErrorKind::Invalid,
        }
    }

    const fn limited(limit: DecodeLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Limited(limit),
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Pagination(error) => error.fmt(formatter),
            DecodeErrorKind::Invalid | DecodeErrorKind::Limited(_) => {
                formatter.write_str("invalid Pages section settings payload")
            },
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        Self {
            kind: DecodeErrorKind::Pagination(error),
        }
    }
}

/// Decode the three pagination scalars from an already-preflighted payload.
///
/// The generated lazy view borrows `source`, retains no repeated-element or
/// unknown-field storage, and is dropped before this borrow-free result is
/// returned.
pub fn decode_pagination(
    source: &[u8],
    options: DecodeOptions,
) -> Result<PaginationSnapshot, DecodeError> {
    let mut budget = Budget::new(source, options)?;
    // Keep the strict wire pass even though pagination only projects three
    // scalar fields.  Besides accounting every encoded field, this pass
    // bounds opaque unknown records and groups before Buffa sees the source.
    budget.charge_work(source.len())?;
    strict_pagination(source, &mut budget)?;

    // The generated view is intentionally retained as the value projection;
    // the strict pass above only establishes finite traversal and wire
    // framing.  Charge its root traversal separately, matching the aggregate
    // settings decoder's exact work accounting.
    budget.charge_work(source.len())?;
    let view: projection::PagesSectionPaginationArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    Ok(PaginationSnapshot {
        section_start_kind: view.section_start_kind,
        section_page_number_kind: view.section_page_number_kind,
        section_page_number_start: view.section_page_number_start,
    })
}

/// Decode only the optional native section name from an already-preflighted
/// payload.
///
/// The section envelope has many legacy fields whose decoding belongs to
/// other callers.  This ingress deliberately routes only field 26 through
/// the generated lazy view: all other root fields are wire-framed and
/// bounded, then presented as opaque bytes to the name projection.  The
/// caller-owned payload remains the preservation authority.
pub fn decode_section_name<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<Option<&'source str>, DecodeError> {
    let mut budget = Budget::new(source, options)?;
    budget.charge_work(source.len())?;

    let mut remaining = source;
    let mut name_field = None;
    while !remaining.is_empty() {
        let before = remaining;
        let Some(field) = next_root_field(&mut remaining, &mut budget, 1)? else {
            break;
        };
        if field.number != SECTION_NAME_FIELD {
            continue;
        }
        if name_field.is_some() {
            return Err(DecodeError::invalid());
        }
        let bytes = field.length_delimited()?;
        budget.charge_name(bytes.len())?;
        if bytes.contains(&0) {
            return Err(DecodeError::invalid());
        }
        let consumed = before
            .len()
            .checked_sub(remaining.len())
            .ok_or_else(DecodeError::invalid)?;
        name_field = Some(&before[..consumed]);
    }

    let projection_source = name_field.unwrap_or(&[]);
    budget.charge_work(projection_source.len())?;
    let view: projection::PagesSectionSettingsArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(projection_source)
        .map_err(|_error| DecodeError::invalid())?;
    Ok(view.name)
}

/// Borrowed, presence-preserving aggregate settings from one native section.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct SectionSettingsSnapshot<'source> {
    inherit_previous_header_footer: Option<bool>,
    section_template_first_page_different: Option<bool>,
    section_template_even_odd_pages_different: Option<bool>,
    section_start_kind: Option<u32>,
    section_page_number_kind: Option<u32>,
    section_page_number_start: Option<u32>,
    first_section_template_page: Option<SectionReferenceSnapshot>,
    even_section_template_page: Option<SectionReferenceSnapshot>,
    odd_section_template_page: Option<SectionReferenceSnapshot>,
    name: Option<&'source str>,
    section_template_first_page_hides_header_footer: Option<bool>,
    user_defined_guide_storage: Option<SectionReferenceSnapshot>,
}

impl<'source> SectionSettingsSnapshot<'source> {
    /// Optional native header/footer inheritance flag from field 17.
    #[must_use]
    pub const fn inherit_previous_header_footer(self) -> Option<bool> {
        self.inherit_previous_header_footer
    }

    /// Optional native first-page distinction flag from field 18.
    #[must_use]
    pub const fn section_template_first_page_different(self) -> Option<bool> {
        self.section_template_first_page_different
    }

    /// Optional native even/odd distinction flag from field 19.
    #[must_use]
    pub const fn section_template_even_odd_pages_different(self) -> Option<bool> {
        self.section_template_even_odd_pages_different
    }

    /// Optional native section-start discriminant from field 20.
    #[must_use]
    pub const fn section_start_kind(self) -> Option<u32> {
        self.section_start_kind
    }

    /// Optional native page-numbering discriminant from field 21.
    #[must_use]
    pub const fn section_page_number_kind(self) -> Option<u32> {
        self.section_page_number_kind
    }

    /// Optional native non-zero first page number from field 22.
    #[must_use]
    pub const fn section_page_number_start(self) -> Option<u32> {
        self.section_page_number_start
    }

    /// Optional first-page template reference from field 23.
    #[must_use]
    pub const fn first_section_template_page(self) -> Option<SectionReferenceSnapshot> {
        self.first_section_template_page
    }

    /// Optional even-page template reference from field 24.
    #[must_use]
    pub const fn even_section_template_page(self) -> Option<SectionReferenceSnapshot> {
        self.even_section_template_page
    }

    /// Optional odd-page template reference from field 25.
    #[must_use]
    pub const fn odd_section_template_page(self) -> Option<SectionReferenceSnapshot> {
        self.odd_section_template_page
    }

    /// Optional UTF-8 section name borrowed directly from field 26.
    #[must_use]
    pub const fn name(self) -> Option<&'source str> {
        self.name
    }

    /// Optional native first-page header/footer hiding flag from field 28.
    #[must_use]
    pub const fn section_template_first_page_hides_header_footer(self) -> Option<bool> {
        self.section_template_first_page_hides_header_footer
    }

    /// Optional user-defined-guide map reference from field 29.
    #[must_use]
    pub const fn user_defined_guide_storage(self) -> Option<SectionReferenceSnapshot> {
        self.user_defined_guide_storage
    }
}

/// Exact finite consumption of one aggregate section-settings projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    name_bytes: usize,
}

impl DecodeReport {
    /// Encoded field records visited by strict routing.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Bytes visited by the strict and Buffa root/reference passes.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Greatest protobuf message or unknown-group depth reached.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Bytes borrowed by the optional section name.
    #[must_use]
    pub const fn name_bytes(self) -> usize {
        self.name_bytes
    }
}

/// Decode all aggregate section settings without exposing generated values.
pub fn decode_section_settings<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<SectionSettingsSnapshot<'source>, DecodeError> {
    Ok(decode_section_settings_with_report(source, options)?.0)
}

/// Decode aggregate section settings and report exact finite consumption.
pub fn decode_section_settings_with_report<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(SectionSettingsSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    budget.charge_work(source.len())?;
    let strict = strict_section_settings(source, &mut budget)?;

    budget.charge_work(source.len())?;
    let view: projection::PagesSectionSettingsArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::invalid())?;
    let first_section_template_page = {
        charge_nested_reference_work(strict.first_section_template_page, &mut budget)?;
        let nested_view = view.first_section_template_page.get()?;
        nested_view.as_ref().map(project_reference).transpose()?
    };
    let even_section_template_page = {
        charge_nested_reference_work(strict.even_section_template_page, &mut budget)?;
        let nested_view = view.even_section_template_page.get()?;
        nested_view.as_ref().map(project_reference).transpose()?
    };
    let odd_section_template_page = {
        charge_nested_reference_work(strict.odd_section_template_page, &mut budget)?;
        let nested_view = view.odd_section_template_page.get()?;
        nested_view.as_ref().map(project_reference).transpose()?
    };
    let user_defined_guide_storage = {
        charge_nested_reference_work(strict.user_defined_guide_storage, &mut budget)?;
        let nested_view = view.user_defined_guide_storage.get()?;
        nested_view.as_ref().map(project_reference).transpose()?
    };
    let projected = SectionSettingsSnapshot {
        inherit_previous_header_footer: view.inherit_previous_header_footer,
        section_template_first_page_different: view.section_template_first_page_different,
        section_template_even_odd_pages_different: view.section_template_even_odd_pages_different,
        section_start_kind: view.section_start_kind,
        section_page_number_kind: view.section_page_number_kind,
        section_page_number_start: view.section_page_number_start,
        first_section_template_page,
        even_section_template_page,
        odd_section_template_page,
        name: view.name,
        section_template_first_page_hides_header_footer: view
            .section_template_first_page_hides_header_footer,
        user_defined_guide_storage,
    };
    if projected != strict.snapshot {
        return Err(DecodeError::invalid());
    }
    Ok((strict.snapshot, budget.report()))
}

const INHERIT_HEADER_FOOTER_FIELD: u32 = 17;
const FIRST_PAGE_DIFFERENT_FIELD: u32 = 18;
const EVEN_ODD_PAGES_DIFFERENT_FIELD: u32 = 19;
const SECTION_START_FIELD: u32 = 20;
const PAGE_NUMBERING_FIELD: u32 = 21;
const STARTING_PAGE_NUMBER_FIELD: u32 = 22;
const FIRST_TEMPLATE_FIELD: u32 = 23;
const EVEN_TEMPLATE_FIELD: u32 = 24;
const ODD_TEMPLATE_FIELD: u32 = 25;
const SECTION_NAME_FIELD: u32 = 26;
const FIRST_PAGE_HIDES_HEADER_FOOTER_FIELD: u32 = 28;
const GUIDE_STORAGE_FIELD: u32 = 29;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const MAX_RECURSION: u32 = 64;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

fn validate_options(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let hard_bytes =
        usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_conversion| DecodeError::invalid())?;
    if options.max_message_bytes > hard_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: options.max_message_bytes,
            maximum: hard_bytes,
        }));
    }
    if source.len() > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: source.len(),
            maximum: options.max_message_bytes,
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION,
        }));
    }
    Ok(())
}

struct StrictSectionSettings<'source> {
    snapshot: SectionSettingsSnapshot<'source>,
    first_section_template_page: Option<&'source [u8]>,
    even_section_template_page: Option<&'source [u8]>,
    odd_section_template_page: Option<&'source [u8]>,
    user_defined_guide_storage: Option<&'source [u8]>,
}

fn strict_pagination(source: &[u8], budget: &mut Budget) -> Result<(), DecodeError> {
    let mut remaining = source;
    while let Some(_field) = next_root_field(&mut remaining, budget, 1)? {}
    Ok(())
}

fn strict_section_settings<'source>(
    source: &'source [u8],
    budget: &mut Budget,
) -> Result<StrictSectionSettings<'source>, DecodeError> {
    let mut snapshot = SectionSettingsSnapshot::default();
    let mut first_section_template_page = None;
    let mut even_section_template_page = None;
    let mut odd_section_template_page = None;
    let mut user_defined_guide_storage = None;
    let mut remaining = source;
    while let Some(field) = next_root_field(&mut remaining, budget, 1)? {
        match field.number {
            INHERIT_HEADER_FOOTER_FIELD => {
                if snapshot.inherit_previous_header_footer.is_some() {
                    return Err(DecodeError::invalid());
                }
                snapshot.inherit_previous_header_footer = Some(canonical_bool(field.varint()?)?);
            },
            FIRST_PAGE_DIFFERENT_FIELD => {
                if snapshot.section_template_first_page_different.is_some() {
                    return Err(DecodeError::invalid());
                }
                snapshot.section_template_first_page_different =
                    Some(canonical_bool(field.varint()?)?);
            },
            EVEN_ODD_PAGES_DIFFERENT_FIELD => {
                if snapshot.section_template_even_odd_pages_different.is_some() {
                    return Err(DecodeError::invalid());
                }
                snapshot.section_template_even_odd_pages_different =
                    Some(canonical_bool(field.varint()?)?);
            },
            SECTION_START_FIELD => {
                if snapshot.section_start_kind.is_some() {
                    return Err(DecodeError::invalid());
                }
                snapshot.section_start_kind = Some(canonical_u32(field.varint()?)?);
            },
            PAGE_NUMBERING_FIELD => {
                if snapshot.section_page_number_kind.is_some() {
                    return Err(DecodeError::invalid());
                }
                snapshot.section_page_number_kind = Some(canonical_u32(field.varint()?)?);
            },
            STARTING_PAGE_NUMBER_FIELD => {
                if snapshot.section_page_number_start.is_some() {
                    return Err(DecodeError::invalid());
                }
                let number = canonical_u32(field.varint()?)?;
                if number == 0 {
                    return Err(DecodeError::invalid());
                }
                snapshot.section_page_number_start = Some(number);
            },
            FIRST_TEMPLATE_FIELD => {
                if snapshot.first_section_template_page.is_some() {
                    return Err(DecodeError::invalid());
                }
                let payload = field.length_delimited()?;
                budget.charge_work(payload.len())?;
                snapshot.first_section_template_page = Some(strict_reference(payload, budget, 2)?);
                first_section_template_page = Some(payload);
            },
            EVEN_TEMPLATE_FIELD => {
                if snapshot.even_section_template_page.is_some() {
                    return Err(DecodeError::invalid());
                }
                let payload = field.length_delimited()?;
                budget.charge_work(payload.len())?;
                snapshot.even_section_template_page = Some(strict_reference(payload, budget, 2)?);
                even_section_template_page = Some(payload);
            },
            ODD_TEMPLATE_FIELD => {
                if snapshot.odd_section_template_page.is_some() {
                    return Err(DecodeError::invalid());
                }
                let payload = field.length_delimited()?;
                budget.charge_work(payload.len())?;
                snapshot.odd_section_template_page = Some(strict_reference(payload, budget, 2)?);
                odd_section_template_page = Some(payload);
            },
            SECTION_NAME_FIELD => {
                if snapshot.name.is_some() {
                    return Err(DecodeError::invalid());
                }
                let bytes = field.length_delimited()?;
                budget.charge_name(bytes.len())?;
                let name = std::str::from_utf8(bytes).map_err(|_error| DecodeError::invalid())?;
                if name.contains('\0') {
                    return Err(DecodeError::invalid());
                }
                snapshot.name = Some(name);
            },
            FIRST_PAGE_HIDES_HEADER_FOOTER_FIELD => {
                if snapshot
                    .section_template_first_page_hides_header_footer
                    .is_some()
                {
                    return Err(DecodeError::invalid());
                }
                snapshot.section_template_first_page_hides_header_footer =
                    Some(canonical_bool(field.varint()?)?);
            },
            GUIDE_STORAGE_FIELD => {
                if snapshot.user_defined_guide_storage.is_some() {
                    return Err(DecodeError::invalid());
                }
                let payload = field.length_delimited()?;
                budget.charge_work(payload.len())?;
                snapshot.user_defined_guide_storage = Some(strict_reference(payload, budget, 2)?);
                user_defined_guide_storage = Some(payload);
            },
            _ => {},
        }
    }
    Ok(StrictSectionSettings {
        snapshot,
        first_section_template_page,
        even_section_template_page,
        odd_section_template_page,
        user_defined_guide_storage,
    })
}

fn strict_reference(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<SectionReferenceSnapshot, DecodeError> {
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    let mut remaining = source;
    while let Some(field) = next_root_field(&mut remaining, budget, depth)? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::invalid());
                }
                identifier =
                    Some(NonZeroU64::new(field.varint()?).ok_or_else(DecodeError::invalid)?);
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if deprecated_type.is_some() {
                    return Err(DecodeError::invalid());
                }
                let value = field.varint()?;
                if value > 0x7fff_ffff && value < MIN_SIGN_EXTENDED_INT32 {
                    return Err(DecodeError::invalid());
                }
                let value = value as i32;
                deprecated_type = Some(value);
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                if deprecated_is_external.is_some() {
                    return Err(DecodeError::invalid());
                }
                deprecated_is_external = Some(canonical_bool(field.varint()?)?);
            },
            _ => {},
        }
    }
    Ok(SectionReferenceSnapshot {
        identifier: identifier.ok_or_else(DecodeError::invalid)?,
        deprecated_type,
        deprecated_is_external,
    })
}

fn project_reference(
    view: &projection::ReferenceLazyView<'_>,
) -> Result<SectionReferenceSnapshot, DecodeError> {
    if !view.has_identifier() {
        return Err(DecodeError::invalid());
    }
    Ok(SectionReferenceSnapshot {
        identifier: NonZeroU64::new(view.identifier).ok_or_else(DecodeError::invalid)?,
        deprecated_type: view.deprecated_type,
        deprecated_is_external: view.deprecated_is_external,
    })
}

fn charge_nested_reference_work(
    source: Option<&[u8]>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    if let Some(source) = source {
        // The hidden lazy `.get()` below traverses this selected nested
        // message. Charge the same payload once for the Buffa pass as the
        // strict pass charged before parsing it. Unselected root payloads
        // remain covered only by each full-root pass.
        budget.charge_work(source.len())?;
    }
    Ok(())
}

#[derive(Clone, Copy)]
struct StrictField<'source> {
    number: u32,
    wire_type: u8,
    value: StrictValue<'source>,
}

impl<'source> StrictField<'source> {
    fn varint(self) -> Result<u64, DecodeError> {
        match self.value {
            StrictValue::Varint(value) if self.wire_type == 0 => Ok(value),
            StrictValue::Varint(_) | StrictValue::LengthDelimited(_) | StrictValue::Other => {
                Err(DecodeError::invalid())
            },
        }
    }

    fn length_delimited(self) -> Result<&'source [u8], DecodeError> {
        match self.value {
            StrictValue::LengthDelimited(value) if self.wire_type == 2 => Ok(value),
            StrictValue::Varint(_) | StrictValue::LengthDelimited(_) | StrictValue::Other => {
                Err(DecodeError::invalid())
            },
        }
    }
}

#[derive(Clone, Copy)]
enum StrictValue<'source> {
    Varint(u64),
    LengthDelimited(&'source [u8]),
    Other,
}

enum ParseItem<'source> {
    Field(StrictField<'source>),
    EndGroup(u32),
}

fn next_root_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<StrictField<'source>>, DecodeError> {
    match parse_field(source, budget, depth)? {
        Some(ParseItem::Field(field)) => Ok(Some(field)),
        Some(ParseItem::EndGroup(_)) => Err(DecodeError::invalid()),
        None => Ok(None),
    }
}

fn parse_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<ParseItem<'source>>, DecodeError> {
    if source.is_empty() {
        return Ok(None);
    }
    budget.observe_depth(depth)?;
    budget.charge_field()?;
    let tag = take_varint(source)?;
    let number = u32::try_from(tag >> 3).map_err(|_conversion| DecodeError::invalid())?;
    let wire_type = u8::try_from(tag & 7).map_err(|_conversion| DecodeError::invalid())?;
    if number == 0 || number > MAX_FIELD_NUMBER {
        return Err(DecodeError::invalid());
    }
    let value = match wire_type {
        0 => StrictValue::Varint(take_varint(source)?),
        1 => {
            take(source, 8)?;
            StrictValue::Other
        },
        2 => {
            let length = usize::try_from(take_varint(source)?)
                .map_err(|_conversion| DecodeError::invalid())?;
            StrictValue::LengthDelimited(take(source, length)?)
        },
        3 => {
            let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
            skip_group(source, number, budget, child_depth)?;
            StrictValue::Other
        },
        4 => return Ok(Some(ParseItem::EndGroup(number))),
        5 => {
            take(source, 4)?;
            StrictValue::Other
        },
        _ => return Err(DecodeError::invalid()),
    };
    Ok(Some(ParseItem::Field(StrictField {
        number,
        wire_type,
        value,
    })))
}

fn skip_group(
    source: &mut &[u8],
    expected_number: u32,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    loop {
        match parse_field(source, budget, depth)? {
            Some(ParseItem::Field(_)) => {},
            Some(ParseItem::EndGroup(number)) if number == expected_number => return Ok(()),
            Some(ParseItem::EndGroup(_)) | None => return Err(DecodeError::invalid()),
        }
    }
}

fn take<'source>(source: &mut &'source [u8], amount: usize) -> Result<&'source [u8], DecodeError> {
    if source.len() < amount {
        return Err(DecodeError::invalid());
    }
    let (selected, remaining) = source.split_at(amount);
    *source = remaining;
    Ok(selected)
}

fn take_varint(source: &mut &[u8]) -> Result<u64, DecodeError> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *original.get(index).ok_or_else(DecodeError::invalid)?;
        if index == 9 && byte > 1 {
            return Err(DecodeError::invalid());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = index + 1;
            if encoded_varint_len(value) != consumed {
                return Err(DecodeError::invalid());
            }
            *source = &original[consumed..];
            return Ok(value);
        }
    }
    Err(DecodeError::invalid())
}

const fn encoded_varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (64usize - value.leading_zeros() as usize).div_ceil(7)
    }
}

fn canonical_u32(value: u64) -> Result<u32, DecodeError> {
    u32::try_from(value).map_err(|_conversion| DecodeError::invalid())
}

fn canonical_bool(value: u64) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::invalid()),
    }
}

struct Budget {
    options: DecodeOptions,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    name_bytes: usize,
}

impl Budget {
    fn new(source: &[u8], options: DecodeOptions) -> Result<Self, DecodeError> {
        validate_options(source, options)?;
        let mut budget = Self {
            options,
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            name_bytes: 0,
        };
        budget.observe_depth(1)?;
        Ok(budget)
    }

    fn charge_field(&mut self) -> Result<(), DecodeError> {
        let observed = self.fields.saturating_add(1);
        if observed > self.options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed,
                maximum: self.options.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }

    fn charge_work(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.work_bytes.saturating_add(amount);
        if observed > self.options.max_work_bytes {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed,
                maximum: self.options.max_work_bytes,
            }));
        }
        self.work_bytes = observed;
        Ok(())
    }

    fn charge_name(&mut self, amount: usize) -> Result<(), DecodeError> {
        if amount > self.options.max_name_bytes {
            return Err(DecodeError::limited(DecodeLimit::NameBytes {
                observed: amount,
                maximum: self.options.max_name_bytes,
            }));
        }
        self.name_bytes = amount;
        Ok(())
    }

    fn observe_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.options.recursion_limit {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    const fn report(&self) -> DecodeReport {
        DecodeReport {
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            name_bytes: self.name_bytes,
        }
    }
}

#[cfg(test)]
mod tests;
