//! Strict hidden Buffa projection for the Pages root/body graph leaves.
//!
//! A bounded raw-wire pass rejects ambiguous encodings before Buffa observes
//! the payload. Buffa then supplies a borrowed lazy-view cross-check for the
//! root body references and one section-boundary entry. Generated types never
//! cross this module, and caller-owned source bytes remain the sole
//! preservation representation.

use std::{fmt, num::NonZeroU64};

use buffa::DecodeOptions as BuffaDecodeOptions;

#[path = "../input.rs"]
mod input;
use input::{take_exact, take_varint};

mod read;
use read::{Budget, cross_check_reference, preflight_reference};
pub use read::{decode_document_body, decode_document_root, decode_section_boundary};

mod wire;
use wire::{decode_int32, next_strict_field, require_canonical_bool, require_canonical_int32};

const DOCUMENT_BODY_STORAGE_FIELD: u32 = 4;
const DOCUMENT_INITIAL_SECTION_FIELD: u32 = 5;
const DOCUMENT_SUPER_FIELD: u32 = 15;
const DOCUMENT_FLOATING_DRAWABLES_FIELD: u32 = 3;
const DOCUMENT_THEME_FIELD: u32 = 6;
const DOCUMENT_DRAWABLES_ZORDER_FIELD: u32 = 20;
const DOCUMENT_LEFT_MARGIN_FIELD: u32 = 32;
const DOCUMENT_PAGE_TEMPLATES_FIELD: u32 = 48;
const DOCUMENT_SUPER_SUPER_FIELD: u32 = 1;
const DOCUMENT_LANGUAGE_FIELD: u32 = 3;
const BOUNDARY_CHARACTER_INDEX_FIELD: u32 = 1;
const BOUNDARY_SECTION_FIELD: u32 = 2;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const MAX_RECURSION_LIMIT: u32 = 64;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

/// Explicit finite resource policy for one focused Pages projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
}

impl DecodeOptions {
    /// Build a finite bytes/fields/work/nesting policy.
    ///
    /// Work counts a conservative strict-plus-Buffa scan of each projected
    /// message. A document containing references therefore charges the root
    /// bytes twice and each selected reference payload twice.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
    ) -> Self {
        Self {
            max_message_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
        }
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(self.max_fields)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.recursion_limit)
    }

    fn descend(self) -> Result<Self, DecodeError> {
        let recursion_limit = self
            .recursion_limit
            .checked_sub(1)
            .ok_or_else(DecodeError::recursion_limit)?;
        Ok(Self {
            recursion_limit,
            ..self
        })
    }
}

/// Generated-free, strictly validated `TSP.Reference` values.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ReferenceSnapshot {
    identifier: NonZeroU64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

impl ReferenceSnapshot {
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

/// Borrow-free focused projection of `TP.DocumentArchive`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DocumentBodySnapshot {
    body_storage: Option<ReferenceSnapshot>,
    initial_section: Option<ReferenceSnapshot>,
}

impl DocumentBodySnapshot {
    /// Optional body text-storage reference from field 4.
    #[must_use]
    pub const fn body_storage(self) -> Option<ReferenceSnapshot> {
        self.body_storage
    }

    /// Optional initial section reference from field 5.
    #[must_use]
    pub const fn initial_section(self) -> Option<ReferenceSnapshot> {
        self.initial_section
    }
}

/// Borrowed focused projection of the Pages document-root facts.
//
// The root payload itself is retained as a borrow so callers can keep the
// native bytes authoritative. Singular references and the page-layout scalar
// are copied value facts; repeated page-template references are streamed with
// [`Self::page_templates`] and are never collected into an input-sized
// generated Buffa view.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct DocumentRootSnapshot<'source> {
    source: &'source [u8],
    options: DecodeOptions,
    floating_drawables: Option<ReferenceSnapshot>,
    theme: Option<ReferenceSnapshot>,
    drawables_zorder: Option<ReferenceSnapshot>,
    page_template_count: usize,
    left_margin: Option<f32>,
    document_language: Option<&'source str>,
}

impl<'source> DocumentRootSnapshot<'source> {
    /// Return the exact caller-owned root payload.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    /// Optional `TP.DocumentArchive.floating_drawables` reference.
    #[must_use]
    pub const fn floating_drawables(self) -> Option<ReferenceSnapshot> {
        self.floating_drawables
    }

    /// Optional `TP.DocumentArchive.theme` reference.
    #[must_use]
    pub const fn theme(self) -> Option<ReferenceSnapshot> {
        self.theme
    }

    /// Optional `TP.DocumentArchive.drawables_zorder` reference.
    #[must_use]
    pub const fn drawables_zorder(self) -> Option<ReferenceSnapshot> {
        self.drawables_zorder
    }

    /// Number of repeated `TP.DocumentArchive.page_templates` references.
    #[must_use]
    pub const fn page_template_count(self) -> usize {
        self.page_template_count
    }

    /// Optional `TP.DocumentArchive.left_margin` value.
    #[must_use]
    pub const fn left_margin(self) -> Option<f32> {
        self.left_margin
    }

    /// Optional `TSA.DocumentArchive.document_language` value.
    #[must_use]
    pub const fn document_language(self) -> Option<&'source str> {
        self.document_language
    }

    /// Stream page-template references in native source order.
    //
    // Each item is independently checked against the hidden lazy Buffa
    // `TSP.Reference` view. The strict root pass performed by
    // [`decode_document_root`] has already validated every item, so this
    // iterator does not retain a collection or defer an unchecked payload.
    #[must_use]
    pub fn page_templates(self) -> PageTemplateIter<'source> {
        PageTemplateIter {
            remaining: self.source,
            yielded: 0,
            maximum: self.page_template_count,
            options: self.options,
        }
    }
}

/// Allocation-free iterator over repeated Pages page-template references.
#[derive(Debug, Clone, Copy)]
pub struct PageTemplateIter<'source> {
    remaining: &'source [u8],
    yielded: usize,
    maximum: usize,
    options: DecodeOptions,
}

impl<'source> Iterator for PageTemplateIter<'source> {
    type Item = Result<ReferenceSnapshot, DecodeError>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.yielded >= self.maximum {
            return None;
        }
        let mut budget = Budget::new(self.options);
        loop {
            let field = match next_strict_field(&mut self.remaining, self.options, &mut budget) {
                Ok(Some(field)) => field,
                Ok(None) => {
                    self.yielded = self.maximum;
                    return Some(Err(DecodeError::projection()));
                },
                Err(error) => {
                    self.remaining = &[];
                    self.yielded = self.maximum;
                    return Some(Err(error));
                },
            };
            if field.number != DOCUMENT_PAGE_TEMPLATES_FIELD {
                continue;
            }
            let payload = match field.length_delimited() {
                Ok(payload) => payload,
                Err(error) => {
                    self.remaining = &[];
                    self.yielded = self.maximum;
                    return Some(Err(error));
                },
            };
            let nested_options = match self.options.descend() {
                Ok(options) => options,
                Err(error) => {
                    self.remaining = &[];
                    self.yielded = self.maximum;
                    return Some(Err(error));
                },
            };
            let strict = match preflight_reference(payload, nested_options, &mut budget) {
                Ok(strict) => strict,
                Err(error) => {
                    self.remaining = &[];
                    self.yielded = self.maximum;
                    return Some(Err(error));
                },
            };
            self.yielded = self.yielded.saturating_add(1);
            return Some(cross_check_reference(payload, strict, self.options));
        }
    }
}

impl std::iter::FusedIterator for PageTemplateIter<'_> {}

/// Borrow-free focused projection of one Pages section-boundary entry.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SectionBoundarySnapshot {
    character_index: u32,
    section: Option<ReferenceSnapshot>,
}

impl SectionBoundarySnapshot {
    /// UTF-16 character index stored by the native entry.
    #[must_use]
    pub const fn character_index(self) -> u32 {
        self.character_index
    }

    /// Optional native section reference stored in the entry's `object` field.
    #[must_use]
    pub const fn section(self) -> Option<ReferenceSnapshot> {
        self.section
    }
}

/// Failure from strict Pages body-graph preflight or its Buffa cross-check.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    ZeroIdentifier(&'static str),
    FieldLimit { observed: usize, maximum: usize },
    WorkLimit { observed: usize, maximum: usize },
    Projection,
}

impl DecodeError {
    fn recursion_limit() -> Self {
        buffa::DecodeError::RecursionLimitExceeded.into()
    }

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

    const fn zero_identifier(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::ZeroIdentifier(field),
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

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }

    /// Required known field absent from the source, when applicable.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::DuplicateSingular(_)
            | DecodeErrorKind::NonCanonical(_)
            | DecodeErrorKind::ZeroIdentifier(_)
            | DecodeErrorKind::FieldLimit { .. }
            | DecodeErrorKind::WorkLimit { .. }
            | DecodeErrorKind::Projection => None,
        }
    }

    /// Singular known field repeated in the source, when applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::MissingRequired(_)
            | DecodeErrorKind::NonCanonical(_)
            | DecodeErrorKind::ZeroIdentifier(_)
            | DecodeErrorKind::FieldLimit { .. }
            | DecodeErrorKind::WorkLimit { .. }
            | DecodeErrorKind::Projection => None,
        }
    }

    /// Stable canonicality failure reason, when applicable.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::MissingRequired(_)
            | DecodeErrorKind::DuplicateSingular(_)
            | DecodeErrorKind::ZeroIdentifier(_)
            | DecodeErrorKind::FieldLimit { .. }
            | DecodeErrorKind::WorkLimit { .. }
            | DecodeErrorKind::Projection => None,
        }
    }

    /// Reference field carrying a forbidden zero identifier, when applicable.
    #[must_use]
    pub const fn zero_identifier_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::ZeroIdentifier(field) => Some(field),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::MissingRequired(_)
            | DecodeErrorKind::DuplicateSingular(_)
            | DecodeErrorKind::NonCanonical(_)
            | DecodeErrorKind::FieldLimit { .. }
            | DecodeErrorKind::WorkLimit { .. }
            | DecodeErrorKind::Projection => None,
        }
    }

    /// Observed and configured field counts for a field-limit failure.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::FieldLimit { observed, maximum } => Some((observed, maximum)),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::MissingRequired(_)
            | DecodeErrorKind::DuplicateSingular(_)
            | DecodeErrorKind::NonCanonical(_)
            | DecodeErrorKind::ZeroIdentifier(_)
            | DecodeErrorKind::WorkLimit { .. }
            | DecodeErrorKind::Projection => None,
        }
    }

    /// Observed and configured work bytes for a work-limit failure.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::WorkLimit { observed, maximum } => Some((observed, maximum)),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::MissingRequired(_)
            | DecodeErrorKind::DuplicateSingular(_)
            | DecodeErrorKind::NonCanonical(_)
            | DecodeErrorKind::ZeroIdentifier(_)
            | DecodeErrorKind::FieldLimit { .. }
            | DecodeErrorKind::Projection => None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required field {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::ZeroIdentifier(field) => {
                write!(formatter, "{field} is zero")
            },
            DecodeErrorKind::FieldLimit { observed, maximum } => write!(
                formatter,
                "Pages body projection visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::WorkLimit { observed, maximum } => write!(
                formatter,
                "Pages body projection requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Projection => formatter
                .write_str("Pages body strict preflight disagrees with the Buffa projection"),
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        Self {
            kind: DecodeErrorKind::Wire(error),
        }
    }
}

#[cfg(test)]
mod tests;
