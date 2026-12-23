//! Hidden Buffa projection for `KN.ShowArchive`.
//!
//! A strict, allocation-free wire preflight completes before Buffa sees the
//! payload. The generated lazy view then projects only direct references,
//! presentation size, and scalar settings. The repeated slide tree is routed
//! by hand, so untrusted slide count never creates a generated repeated-field
//! vector. Caller-owned bytes remain authoritative for preservation.

use std::fmt;

use buffa::DecodeOptions as BuffaDecodeOptions;

#[path = "../input.rs"]
mod input;
use input::{take_exact, take_varint};

#[path = "root_field.rs"]
mod root_field;
use root_field::next_strict_field;

mod wire;
use wire::{
    ParseItem, StrictField, mark_singular, parse_strict_field, require_canonical_bool,
    require_canonical_int32, require_seen,
};

mod read;
pub use read::{
    decode_references, decode_references_with_report, decode_settings, decode_show,
    decode_slide_reference_at,
};

const SHOW_UI_STATE_FIELD: u32 = 1;
const SHOW_THEME_FIELD: u32 = 2;
const SHOW_SLIDE_TREE_FIELD: u32 = 3;
const SHOW_SIZE_FIELD: u32 = 4;
const SHOW_STYLESHEET_FIELD: u32 = 5;
const SHOW_SLIDE_NUMBERS_VISIBLE_FIELD: u32 = 6;
const SHOW_RECORDING_FIELD: u32 = 7;
const SHOW_LOOP_PRESENTATION_FIELD: u32 = 8;
const SHOW_MODE_FIELD: u32 = 9;
const SHOW_AUTOPLAY_TRANSITION_DELAY_FIELD: u32 = 10;
const SHOW_AUTOPLAY_BUILD_DELAY_FIELD: u32 = 11;
const SHOW_IDLE_TIMER_ACTIVE_FIELD: u32 = 15;
const SHOW_IDLE_TIMER_DELAY_FIELD: u32 = 16;
const SHOW_SOUNDTRACK_FIELD: u32 = 17;
const SHOW_AUTOMATICALLY_PLAYS_UPON_OPEN_FIELD: u32 = 18;
const SHOW_SLIDE_LIST_FIELD: u32 = 19;

const SLIDE_TREE_ROOT_FIELD: u32 = 1;
const SLIDE_TREE_SLIDES_FIELD: u32 = 2;

const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;

const SIZE_WIDTH_FIELD: u32 = 1;
const SIZE_HEIGHT_FIELD: u32 = 2;

const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;
const MAX_RECURSION_LIMIT: u32 = 64;

/// Finite resource profile for one Keynote show projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_slide_references: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
}

impl DecodeOptions {
    /// Build an explicit finite profile.
    ///
    /// The compatibility constructor derives conservative field and aggregate
    /// scan-work ceilings from the byte ceiling. Callers that already have
    /// independent wire limits can replace those two ceilings with the
    /// `with_max_*` builders.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_slide_references: usize,
        recursion_limit: u32,
    ) -> Self {
        Self {
            max_message_bytes,
            max_slide_references,
            max_fields: max_message_bytes.saturating_mul(4),
            max_work_bytes: max_message_bytes.saturating_mul(8),
            recursion_limit,
        }
    }

    /// Replace the aggregate handwritten field-visit ceiling.
    #[must_use]
    pub const fn with_max_fields(mut self, max_fields: usize) -> Self {
        self.max_fields = max_fields;
        self
    }

    /// Replace the aggregate strict-plus-Buffa scan-work ceiling in bytes.
    #[must_use]
    pub const fn with_max_work_bytes(mut self, max_work_bytes: usize) -> Self {
        self.max_work_bytes = max_work_bytes;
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

    fn descend(self, budget: &Budget) -> Result<Self, DecodeError> {
        if self.recursion_limit <= 1 {
            return Err(budget.nesting_limit());
        }
        Ok(Self {
            recursion_limit: self.recursion_limit - 1,
            ..self
        })
    }
}

/// Failure from the bounded Keynote show projection.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

/// A content-free exact byte or nesting resource failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum WireResourceLimit {
    /// Complete input bytes exceeded the configured or Buffa hard ceiling.
    Bytes {
        /// Exact input or configured value that exceeded the ceiling.
        observed: usize,
        /// Exact applied ceiling.
        maximum: usize,
    },
    /// Configured or traversed nesting exceeded its exact ceiling.
    Nesting {
        /// Exact configured value or first rejected depth.
        observed: u32,
        /// Exact applied ceiling.
        maximum: u32,
    },
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    Resource(WireResourceLimit),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    SlideReferenceLimit { observed: usize, maximum: usize },
    FieldLimit { observed: usize, maximum: usize },
    WorkLimit { observed: usize, maximum: usize },
    Allocation { amount: usize },
    Projection,
}

impl DecodeError {
    const fn missing_required(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::MissingRequired(field),
        }
    }

    const fn duplicate_singular(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::DuplicateSingular(field),
        }
    }

    const fn noncanonical(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(reason),
        }
    }

    const fn slide_reference_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::SlideReferenceLimit { observed, maximum },
        }
    }

    const fn field_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::FieldLimit { observed, maximum },
        }
    }

    const fn work_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::WorkLimit { observed, maximum },
        }
    }

    const fn allocation(amount: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation { amount },
        }
    }

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }

    /// Required schema field absent from the source, when applicable.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::Resource(_)
            | DecodeErrorKind::DuplicateSingular(_)
            | DecodeErrorKind::NonCanonical(_)
            | DecodeErrorKind::SlideReferenceLimit { .. }
            | DecodeErrorKind::FieldLimit { .. }
            | DecodeErrorKind::WorkLimit { .. }
            | DecodeErrorKind::Allocation { .. }
            | DecodeErrorKind::Projection => None,
        }
    }

    /// Singular schema field repeated in the source, when applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::Resource(_)
            | DecodeErrorKind::MissingRequired(_)
            | DecodeErrorKind::NonCanonical(_)
            | DecodeErrorKind::SlideReferenceLimit { .. }
            | DecodeErrorKind::FieldLimit { .. }
            | DecodeErrorKind::WorkLimit { .. }
            | DecodeErrorKind::Allocation { .. }
            | DecodeErrorKind::Projection => None,
        }
    }

    /// Stable reason for a non-canonical known wire representation.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::Resource(_)
            | DecodeErrorKind::MissingRequired(_)
            | DecodeErrorKind::DuplicateSingular(_)
            | DecodeErrorKind::SlideReferenceLimit { .. }
            | DecodeErrorKind::FieldLimit { .. }
            | DecodeErrorKind::WorkLimit { .. }
            | DecodeErrorKind::Allocation { .. }
            | DecodeErrorKind::Projection => None,
        }
    }

    /// Observed and maximum slide-reference counts for a resource failure.
    #[must_use]
    pub const fn slide_reference_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::SlideReferenceLimit { observed, maximum } => Some((observed, maximum)),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::Resource(_)
            | DecodeErrorKind::MissingRequired(_)
            | DecodeErrorKind::DuplicateSingular(_)
            | DecodeErrorKind::NonCanonical(_)
            | DecodeErrorKind::FieldLimit { .. }
            | DecodeErrorKind::WorkLimit { .. }
            | DecodeErrorKind::Allocation { .. }
            | DecodeErrorKind::Projection => None,
        }
    }

    /// Exact observed and configured field counts for a field-limit failure.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::FieldLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Exact observed and configured work bytes for a work-limit failure.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::WorkLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Exact byte or nesting resource failure, when applicable.
    #[must_use]
    pub const fn wire_resource_limit(&self) -> Option<WireResourceLimit> {
        let DecodeErrorKind::Resource(limit) = self.kind else {
            return None;
        };
        Some(limit)
    }

    /// Requested retained-reference capacity for an allocation failure.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self.kind {
            DecodeErrorKind::Allocation { amount } => Some(amount),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::Resource(_)
            | DecodeErrorKind::MissingRequired(_)
            | DecodeErrorKind::DuplicateSingular(_)
            | DecodeErrorKind::NonCanonical(_)
            | DecodeErrorKind::SlideReferenceLimit { .. }
            | DecodeErrorKind::FieldLimit { .. }
            | DecodeErrorKind::WorkLimit { .. }
            | DecodeErrorKind::Projection => None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::Resource(WireResourceLimit::Bytes { observed, maximum }) => write!(
                formatter,
                "Keynote show projection byte limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(WireResourceLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "Keynote show projection nesting limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required field {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::SlideReferenceLimit { observed, maximum } => write!(
                formatter,
                "Keynote show has {observed} slide references; maximum is {maximum}"
            ),
            DecodeErrorKind::FieldLimit { observed, maximum } => write!(
                formatter,
                "Keynote show projection visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::WorkLimit { observed, maximum } => write!(
                formatter,
                "Keynote show projection requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Allocation { amount } => write!(
                formatter,
                "cannot allocate Keynote slide-reference capacity for {amount} entries"
            ),
            DecodeErrorKind::Projection => {
                formatter.write_str("Keynote show strict preflight disagrees with Buffa projection")
            },
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        Self {
            kind: match error {
                buffa::DecodeError::MessageTooLarge
                | buffa::DecodeError::RecursionLimitExceeded => DecodeErrorKind::Projection,
                other => DecodeErrorKind::Wire(other),
            },
        }
    }
}

/// Raw finite-width presentation size from `TSP.Size`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct RawSize {
    width: f32,
    height: f32,
}

impl RawSize {
    /// Native width scalar.
    #[must_use]
    pub const fn width(self) -> f32 {
        self.width
    }

    /// Native height scalar.
    #[must_use]
    pub const fn height(self) -> f32 {
        self.height
    }
}

/// Optional scalar settings retained from `KN.ShowArchive`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct RawSettings {
    slide_numbers_visible: Option<bool>,
    loop_presentation: Option<bool>,
    mode: Option<i32>,
    autoplay_transition_delay: Option<f64>,
    autoplay_build_delay: Option<f64>,
    idle_timer_active: Option<bool>,
    idle_timer_delay: Option<f64>,
    automatically_plays_upon_open: Option<bool>,
}

impl RawSettings {
    /// Optional native slide-number visibility flag.
    #[must_use]
    pub const fn slide_numbers_visible(self) -> Option<bool> {
        self.slide_numbers_visible
    }

    /// Optional native presentation-loop flag.
    #[must_use]
    pub const fn loop_presentation(self) -> Option<bool> {
        self.loop_presentation
    }

    /// Optional raw show-mode integer, including unknown future values.
    #[must_use]
    pub const fn mode_raw(self) -> Option<i32> {
        self.mode
    }

    /// Optional native autoplay transition delay.
    #[must_use]
    pub const fn autoplay_transition_delay(self) -> Option<f64> {
        self.autoplay_transition_delay
    }

    /// Optional native autoplay build delay.
    #[must_use]
    pub const fn autoplay_build_delay(self) -> Option<f64> {
        self.autoplay_build_delay
    }

    /// Optional native idle-timer activation flag.
    #[must_use]
    pub const fn idle_timer_active(self) -> Option<bool> {
        self.idle_timer_active
    }

    /// Optional native idle-timer delay.
    #[must_use]
    pub const fn idle_timer_delay(self) -> Option<f64> {
        self.idle_timer_delay
    }

    /// Optional native play-on-open flag.
    #[must_use]
    pub const fn automatically_plays_upon_open(self) -> Option<bool> {
        self.automatically_plays_upon_open
    }
}

/// Owned, generated-type-free projection of Keynote presentation settings.
///
/// Unlike [`ShowSnapshot`], this value does not retain the presentation's
/// slide-node identifiers. The complete known show envelope and slide tree
/// are still checked by the strict bounded preflight before Buffa projects the
/// size and scalar settings.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct SettingsSnapshot {
    size: RawSize,
    raw_settings: RawSettings,
}

impl SettingsSnapshot {
    /// Raw native presentation size.
    #[must_use]
    pub const fn size(self) -> RawSize {
        self.size
    }

    /// Optional scalar show settings.
    #[must_use]
    pub const fn raw_settings(self) -> RawSettings {
        self.raw_settings
    }
}

/// Generated-type-free direct reference projection for one Keynote show.
///
/// The strict pass still validates the complete known show envelope and slide
/// tree, but unlike [`ShowSnapshot`] it does not retain the repeated slide
/// identifiers. This keeps compatibility reference indexing scalar-only while
/// preserving the caller-owned source bytes as the representation for writes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ReferencesSnapshot {
    theme_identifier: u64,
    stylesheet_identifier: u64,
    ui_state_identifier: Option<u64>,
    recording_identifier: Option<u64>,
}

/// Borrowed semantic facts from one selected `KN.SlideTreeArchive.slides`
/// reference.
///
/// The nested reference payload is borrowed from the caller-owned show bytes;
/// no slide-order collection is materialized. This snapshot is deliberately
/// separate from [`ShowSnapshot`], whose contract validates and retains the
/// complete slide order.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SlideReferenceSnapshot<'source> {
    raw: &'source [u8],
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

impl<'source> SlideReferenceSnapshot<'source> {
    /// Required native slide-node identifier.
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }

    /// Optional deprecated native type hint, preserving encoded presence.
    #[must_use]
    pub const fn deprecated_type(self) -> Option<i32> {
        self.deprecated_type
    }

    /// Optional deprecated external-reference marker.
    #[must_use]
    pub const fn deprecated_is_external(self) -> Option<bool> {
        self.deprecated_is_external
    }

    /// Exact nested `TSP.Reference` payload borrowed from the source.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
}

impl ReferencesSnapshot {
    /// Identifier of the required Keynote theme object.
    #[must_use]
    pub const fn theme_identifier(self) -> u64 {
        self.theme_identifier
    }

    /// Identifier of the required Keynote stylesheet object.
    #[must_use]
    pub const fn stylesheet_identifier(self) -> u64 {
        self.stylesheet_identifier
    }

    /// Optional identifier of the Keynote show UI-state object.
    #[must_use]
    pub const fn ui_state_identifier(self) -> Option<u64> {
        self.ui_state_identifier
    }

    /// Optional identifier of the Keynote recording object.
    #[must_use]
    pub const fn recording_identifier(self) -> Option<u64> {
        self.recording_identifier
    }
}

/// Exact finite consumption of one generated-type-free reference projection.
///
/// The strict pass accounts for every visited field and source slice, while
/// the lazy Buffa pass contributes its bounded source work. Reference
/// projection retains no owned collection, so successful decodes report zero
/// logical allocations.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct DecodeReport {
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    allocations: usize,
}

impl DecodeReport {
    /// Encoded field records visited by strict routing.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Bytes visited by the strict and lazy Buffa projection passes.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Greatest protobuf message or unknown-group depth reached.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Logical output allocations performed by the reference projection.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
}

/// Owned, generated-type-free Keynote show projection.
#[derive(Debug, Clone, PartialEq)]
pub struct ShowSnapshot {
    theme_identifier: u64,
    slide_node_identifiers: Box<[u64]>,
    size: RawSize,
    raw_settings: RawSettings,
    has_deprecated_root_slide_node: bool,
    has_slide_list: bool,
}

impl ShowSnapshot {
    /// Identifier of the required Keynote theme object.
    #[must_use]
    pub const fn theme_identifier(&self) -> u64 {
        self.theme_identifier
    }

    /// Ordered slide-node identifiers from the native slide tree.
    #[must_use]
    pub fn slide_node_identifiers(&self) -> &[u64] {
        &self.slide_node_identifiers
    }

    /// Raw native presentation size.
    #[must_use]
    pub const fn size(&self) -> RawSize {
        self.size
    }

    /// Optional scalar show settings.
    #[must_use]
    pub const fn raw_settings(&self) -> RawSettings {
        self.raw_settings
    }

    /// Whether the deprecated root-slide-node topology field is present.
    #[must_use]
    pub const fn has_deprecated_root_slide_node(&self) -> bool {
        self.has_deprecated_root_slide_node
    }

    /// Whether the secondary grouped slide-list topology field is present.
    #[must_use]
    pub const fn has_slide_list(&self) -> bool {
        self.has_slide_list
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct RawReference {
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

#[derive(Debug)]
struct ShowPreflight<'source> {
    slide_tree: &'source [u8],
    slide_count: usize,
    projected_nested_bytes: usize,
    size: RawSize,
    raw_settings: RawSettings,
    references: ShowReferences,
    has_deprecated_root_slide_node: bool,
    has_slide_list: bool,
}

#[derive(Debug)]
struct Budget {
    fields: usize,
    work_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    max_nesting: u32,
    root_recursion_limit: u32,
    max_depth: u32,
    allocations: usize,
}

impl Budget {
    const fn new(options: DecodeOptions) -> Self {
        Self {
            fields: 0,
            work_bytes: 0,
            max_fields: options.max_fields,
            max_work_bytes: options.max_work_bytes,
            max_nesting: options.recursion_limit,
            root_recursion_limit: options.recursion_limit,
            max_depth: 0,
            allocations: 0,
        }
    }

    fn charge_field(&mut self, recursion_limit: u32) -> Result<(), DecodeError> {
        let observed = self.fields.saturating_add(1);
        if observed > self.max_fields {
            return Err(DecodeError::field_limit(observed, self.max_fields));
        }
        self.fields = observed;
        let depth = self
            .root_recursion_limit
            .saturating_sub(recursion_limit)
            .saturating_add(1);
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    fn charge_work(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let observed = self.work_bytes.saturating_add(bytes);
        if observed > self.max_work_bytes {
            return Err(DecodeError::work_limit(observed, self.max_work_bytes));
        }
        self.work_bytes = observed;
        Ok(())
    }

    const fn report(&self) -> DecodeReport {
        DecodeReport {
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: self.allocations,
        }
    }

    const fn nesting_limit(&self) -> DecodeError {
        DecodeError {
            kind: DecodeErrorKind::Resource(WireResourceLimit::Nesting {
                observed: self.max_nesting.saturating_add(1),
                maximum: self.max_nesting,
            }),
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct ShowReferences {
    ui_state: Option<RawReference>,
    theme: RawReference,
    stylesheet: RawReference,
    recording: Option<RawReference>,
    soundtrack: Option<RawReference>,
    slide_list: Option<RawReference>,
}

#[cfg(test)]
mod tests;
