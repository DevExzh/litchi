//! Strict private Buffa projection for `TST.TableInfoArchive` model ownership.
//!
//! The strict raw-wire pass canonicalizes every visited field framing before
//! Buffa observes the source. It selects only the required model reference and
//! its non-zero identifier; strict preflight additionally projects the
//! presence-preserving drawable lock state from the required `super` envelope.
//! All other table metadata remains caller-owned bytes and is never
//! materialized or re-encoded.

use std::{fmt, num::NonZeroU64};

use buffa::DecodeOptions as BuffaDecodeOptions;

#[path = "../input.rs"]
mod input;
use input::{take_exact, take_varint};

mod read;
use read::{Budget, decode_table_info_with_budget, validate_decode_input};
pub use read::{decode_table_info, decode_table_info_with_parent, decode_table_model_reference};

mod rewrite;
pub use rewrite::{
    PreparedTableInfoLockRewrite, RewriteExecutionLimits, RewriteExecutionRequirements,
    RewriteOutput, RewriteReport, TableInfoLockRewriteLimits, TableInfoLockRewriteOutput,
    TableInfoLockRewriteReport, TableInfoLockRewriteRequirements, TableInfoLockStateWrite,
    prepare_table_info_lock_rewrite, prepare_table_info_lock_rewrite_with_fingerprint,
    rewrite_table_info_lock, rewrite_table_info_lock_with_report, table_info_fingerprint,
    table_info_source_fingerprint,
};

mod emit;
use emit::{
    adjusted_field_count, append_rewrite_bytes, effective_lock_value, emit_lock_rewrite,
    measure_lock_rewrite, reserve_rewrite_output,
};

mod wire;
use wire::{StrictField, next_strict_field, require_canonical_bool, require_canonical_int32};

const TABLE_SUPER_FIELD: u32 = 1;
const TABLE_MODEL_FIELD: u32 = 2;
const DRAWABLE_PARENT_FIELD: u32 = 2;
const DRAWABLE_LOCKED_FIELD: u32 = 5;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const MAX_RECURSION_LIMIT: u32 = 64;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

/// Explicit finite resource policy for one `TableInfo` model-reference decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_output_bytes: usize,
    max_allocations: usize,
    max_retained_bytes: usize,
    max_scratch_bytes: usize,
}

impl DecodeOptions {
    /// Build a finite bytes/fields/work/nesting policy.
    ///
    /// Work accounts for both the strict scan and Buffa's deferred model
    /// reference access. The selected nested reference is charged separately
    /// because it is scanned and forced after the outer message.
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
            max_output_bytes: max_message_bytes,
            max_allocations: usize::MAX,
            max_retained_bytes: usize::MAX,
            max_scratch_bytes: usize::MAX,
        }
    }

    /// Build conservative finite limits from one known source payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self {
            max_message_bytes: bytes,
            max_fields: bytes.checked_mul(8).unwrap_or(usize::MAX).max(1),
            max_work_bytes: bytes.checked_mul(32).unwrap_or(usize::MAX).max(1),
            recursion_limit: 8,
            max_output_bytes: bytes.checked_mul(2).unwrap_or(usize::MAX).max(1),
            max_allocations: usize::MAX,
            max_retained_bytes: usize::MAX,
            max_scratch_bytes: bytes.checked_mul(8).unwrap_or(usize::MAX).max(1),
        }
    }

    /// Replace the candidate-output ceiling used by prepared rewrites.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Return the candidate-output ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }

    /// Replace the logical allocation ceiling used by prepared rewrites.
    #[must_use]
    pub const fn with_max_allocations(mut self, maximum: usize) -> Self {
        self.max_allocations = maximum;
        self
    }

    /// Return the logical allocation ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_allocations(self) -> usize {
        self.max_allocations
    }

    /// Replace the retained-candidate ceiling used by prepared rewrites.
    #[must_use]
    pub const fn with_max_retained_bytes(mut self, maximum: usize) -> Self {
        self.max_retained_bytes = maximum;
        self
    }

    /// Return the retained-candidate ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_retained_bytes(self) -> usize {
        self.max_retained_bytes
    }

    /// Replace the scratch-byte ceiling used by prepared rewrites.
    #[must_use]
    pub const fn with_max_scratch_bytes(mut self, maximum: usize) -> Self {
        self.max_scratch_bytes = maximum;
        self
    }

    /// Return the scratch-byte ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_scratch_bytes(self) -> usize {
        self.max_scratch_bytes
    }

    /// Replace the input-message ceiling.
    #[must_use]
    pub const fn with_max_message_bytes(mut self, maximum: usize) -> Self {
        self.max_message_bytes = maximum;
        self
    }

    /// Return the input-message ceiling.
    #[must_use]
    pub const fn max_message_bytes(self) -> usize {
        self.max_message_bytes
    }

    /// Replace the strict field ceiling.
    #[must_use]
    pub const fn with_max_fields(mut self, maximum: usize) -> Self {
        self.max_fields = maximum;
        self
    }

    /// Return the strict field ceiling.
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }

    /// Replace the strict work ceiling.
    #[must_use]
    pub const fn with_max_work_bytes(mut self, maximum: usize) -> Self {
        self.max_work_bytes = maximum;
        self
    }

    /// Return the strict work ceiling.
    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }

    /// Replace the protobuf recursion ceiling.
    #[must_use]
    pub const fn with_recursion_limit(mut self, maximum: u32) -> Self {
        self.recursion_limit = maximum;
        self
    }

    /// Return the protobuf recursion ceiling.
    #[must_use]
    pub const fn recursion_limit(self) -> u32 {
        self.recursion_limit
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

/// Typed non-zero reference to a native `TST.TableModelArchive` object.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableModelReference {
    identifier: NonZeroU64,
}

/// Generated-free facts from one `TST.TableInfoArchive`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableInfoSnapshot {
    table_model: TableModelReference,
    locked: Option<bool>,
    parent: Option<NonZeroU64>,
}

impl TableInfoSnapshot {
    /// Required non-zero native `TST.TableModelArchive` object reference.
    #[must_use]
    pub const fn table_model(self) -> TableModelReference {
        self.table_model
    }

    /// Explicit `TSD.DrawableArchive.locked` state, preserving source presence.
    ///
    /// `None` means the native field was absent; it does not apply a UI default.
    #[must_use]
    pub const fn locked(self) -> Option<bool> {
        self.locked
    }

    /// Optional non-zero body/container identifier from
    /// `TST.TableInfoArchive.super.parent`.
    ///
    /// The ordinary [`decode_table_info`] path deliberately leaves this edge
    /// opaque and returns `None`. Callers that need to prove ownership must
    /// opt into [`decode_table_info_with_parent`], which strictly validates
    /// and projects the selected nested reference.
    #[must_use]
    pub const fn parent(self) -> Option<NonZeroU64> {
        self.parent
    }
}

/// Presence-aware lock value for a prepared `TableInfo` rewrite.
///
/// A boolean request represents the semantic lock state.  When the requested
/// state is unlocked, an absent source field remains absent; an explicitly
/// present `false` field remains explicit.  [`Self::explicit`] is available to
/// callers that need to request an exact protobuf presence (`None` removes the
/// field).  This keeps the native absent/false/true distinction intact without
/// exposing the generated `TSD.DrawableArchive` type.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableInfoLockWrite {
    locked: Option<bool>,
    preserve_absent_unlocked: bool,
    expected_fingerprint: Option<u64>,
}

impl TableInfoLockWrite {
    /// Build a semantic lock write from either `bool`, `Option<bool>`, or an
    /// existing request.  `bool` preserves an absent unlocked source field;
    /// `Option<bool>` requests exact protobuf presence.
    #[must_use]
    pub fn new(value: impl Into<Self>) -> Self {
        value.into()
    }

    /// Build a semantic lock write while preserving an absent unlocked field.
    #[must_use]
    pub const fn from_locked(locked: bool) -> Self {
        Self {
            locked: Some(locked),
            preserve_absent_unlocked: true,
            expected_fingerprint: None,
        }
    }

    /// Build an exact presence-preserving write.  `None` removes the lock
    /// field, while `Some(false)` retains an explicit false field.
    #[must_use]
    pub const fn explicit(locked: Option<bool>) -> Self {
        Self {
            locked,
            preserve_absent_unlocked: false,
            expected_fingerprint: None,
        }
    }

    /// Build a request with a complete-source fingerprint expectation.
    #[must_use]
    pub fn with_fingerprint(expected_fingerprint: u64, value: impl Into<Self>) -> Self {
        value.into().expecting_fingerprint(expected_fingerprint)
    }

    /// Add a complete-source fingerprint expectation to this request.
    #[must_use]
    pub const fn expecting_fingerprint(mut self, expected_fingerprint: u64) -> Self {
        self.expected_fingerprint = Some(expected_fingerprint);
        self
    }

    /// Return the requested lock value, including requested presence.
    #[must_use]
    pub const fn locked(self) -> Option<bool> {
        self.locked
    }

    /// Return the requested semantic lock state, treating absence as unlocked.
    #[must_use]
    pub const fn is_locked(self) -> bool {
        matches!(self.locked, Some(true))
    }

    /// Return whether an unlocked source may remain absent.
    #[must_use]
    pub const fn preserves_absent_unlocked(self) -> bool {
        self.preserve_absent_unlocked
    }

    /// Return the optional source fingerprint expectation.
    #[must_use]
    pub const fn expected_fingerprint(self) -> Option<u64> {
        self.expected_fingerprint
    }
}

impl From<bool> for TableInfoLockWrite {
    fn from(locked: bool) -> Self {
        Self::from_locked(locked)
    }
}

impl From<Option<bool>> for TableInfoLockWrite {
    fn from(locked: Option<bool>) -> Self {
        Self::explicit(locked)
    }
}

impl TableModelReference {
    /// Native model object identifier, proven non-zero by strict preflight.
    #[must_use]
    pub const fn identifier(self) -> NonZeroU64 {
        self.identifier
    }
}

/// Failure from `TableInfo` strict preflight or its Buffa cross-check.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

/// A content-free wire-resource classification for [`DecodeError`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum WireResourceLimit {
    /// The input or configured message-byte ceiling could not be honored.
    Bytes {
        /// Input length when it was known at the failure point.
        observed: Option<usize>,
        /// Applied byte ceiling when known.
        maximum: Option<usize>,
    },
    /// The configured or enforced protobuf nesting ceiling was exceeded.
    Nesting {
        /// Configured nesting value when the profile itself was invalid.
        observed: Option<u32>,
        /// Applied nesting ceiling when known.
        maximum: Option<u32>,
    },
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    WireResourceLimit(WireResourceLimit),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    NonLocalReference(&'static str),
    ZeroIdentifier(&'static str),
    FieldLimit { observed: usize, maximum: usize },
    WorkLimit { observed: usize, maximum: usize },
    OutputLimit { observed: usize, maximum: usize },
    AllocationLimit { observed: usize, maximum: usize },
    RetainedLimit { observed: usize, maximum: usize },
    ScratchLimit { observed: usize, maximum: usize },
    Allocation { amount: usize },
    FingerprintMismatch,
    Projection,
}

impl DecodeError {
    fn recursion_limit() -> Self {
        Self::wire_resource_limit_error(WireResourceLimit::Nesting {
            observed: None,
            maximum: None,
        })
    }

    const fn wire_resource_limit_error(limit: WireResourceLimit) -> Self {
        Self {
            kind: DecodeErrorKind::WireResourceLimit(limit),
        }
    }

    fn with_recursion_limit_context(mut self, maximum: u32) -> Self {
        if let DecodeErrorKind::WireResourceLimit(WireResourceLimit::Nesting {
            observed,
            maximum: None,
        }) = self.kind
        {
            self.kind = DecodeErrorKind::WireResourceLimit(WireResourceLimit::Nesting {
                observed,
                maximum: Some(maximum),
            });
        }
        self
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

    const fn nonlocal_reference(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonLocalReference(field),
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

    const fn output_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::OutputLimit { observed, maximum },
        }
    }

    const fn allocation_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::AllocationLimit { observed, maximum },
        }
    }

    const fn retained_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::RetainedLimit { observed, maximum },
        }
    }

    const fn scratch_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::ScratchLimit { observed, maximum },
        }
    }

    const fn allocation(amount: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation { amount },
        }
    }

    const fn fingerprint_mismatch() -> Self {
        Self {
            kind: DecodeErrorKind::FingerprintMismatch,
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
        let DecodeErrorKind::MissingRequired(field) = self.kind else {
            return None;
        };
        Some(field)
    }

    /// Singular schema field repeated in the source, when applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        let DecodeErrorKind::DuplicateSingular(field) = self.kind else {
            return None;
        };
        Some(field)
    }

    /// Stable canonicality failure reason, when applicable.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        let DecodeErrorKind::NonCanonical(reason) = self.kind else {
            return None;
        };
        Some(reason)
    }

    /// Reference field that disqualified the selected parent as local.
    #[must_use]
    pub const fn nonlocal_reference_field(&self) -> Option<&'static str> {
        let DecodeErrorKind::NonLocalReference(field) = self.kind else {
            return None;
        };
        Some(field)
    }

    /// Reference field carrying a forbidden zero identifier, when applicable.
    #[must_use]
    pub const fn zero_identifier_field(&self) -> Option<&'static str> {
        let DecodeErrorKind::ZeroIdentifier(field) = self.kind else {
            return None;
        };
        Some(field)
    }

    /// Observed and configured field counts for a field-limit failure.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::FieldLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Observed and configured work bytes for a work-limit failure.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::WorkLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Observed and configured candidate-output bytes for a rewrite limit.
    #[must_use]
    pub const fn output_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::OutputLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Observed and configured logical output allocations for a rewrite limit.
    #[must_use]
    pub const fn allocation_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::AllocationLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Observed and configured retained bytes for a rewrite limit.
    #[must_use]
    pub const fn retained_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::RetainedLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Observed and configured scratch bytes for a rewrite limit.
    #[must_use]
    pub const fn scratch_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::ScratchLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Requested output allocation when reservation failed.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        let DecodeErrorKind::Allocation { amount } = self.kind else {
            return None;
        };
        Some(amount)
    }

    /// Whether a prepared rewrite observed a stale source fingerprint.
    #[must_use]
    pub const fn is_fingerprint_mismatch(&self) -> bool {
        matches!(self.kind, DecodeErrorKind::FingerprintMismatch)
    }

    /// Wire byte/nesting resource failure, independent of Buffa error text.
    #[must_use]
    pub const fn wire_resource_limit(&self) -> Option<WireResourceLimit> {
        let DecodeErrorKind::WireResourceLimit(limit) = self.kind else {
            return None;
        };
        Some(limit)
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::WireResourceLimit(WireResourceLimit::Bytes { .. }) => {
                formatter.write_str("Numbers TableInfo wire byte limit exceeded")
            },
            DecodeErrorKind::WireResourceLimit(WireResourceLimit::Nesting { .. }) => {
                formatter.write_str("Numbers TableInfo wire nesting limit exceeded")
            },
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required field {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::NonLocalReference(field) => {
                write!(formatter, "{field} is external; expected a local reference")
            },
            DecodeErrorKind::ZeroIdentifier(field) => write!(formatter, "{field} is zero"),
            DecodeErrorKind::FieldLimit { observed, maximum } => write!(
                formatter,
                "Numbers TableInfo projection visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::WorkLimit { observed, maximum } => write!(
                formatter,
                "Numbers TableInfo projection requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::OutputLimit { observed, maximum } => write!(
                formatter,
                "TableInfo lock rewrite produced {observed} output bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::AllocationLimit { observed, maximum } => write!(
                formatter,
                "TableInfo lock rewrite requires {observed} allocations; maximum is {maximum}"
            ),
            DecodeErrorKind::RetainedLimit { observed, maximum } => write!(
                formatter,
                "TableInfo lock rewrite retains {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::ScratchLimit { observed, maximum } => write!(
                formatter,
                "TableInfo lock rewrite requires {observed} scratch bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Allocation { amount } => write!(
                formatter,
                "cannot allocate TableInfo lock rewrite output for {amount} bytes"
            ),
            DecodeErrorKind::FingerprintMismatch => {
                formatter.write_str("TableInfo lock rewrite source fingerprint mismatch")
            },
            DecodeErrorKind::Projection => formatter.write_str(
                "Numbers TableInfo strict preflight disagrees with the Buffa projection",
            ),
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        match error {
            buffa::DecodeError::MessageTooLarge => {
                Self::wire_resource_limit_error(WireResourceLimit::Bytes {
                    observed: None,
                    maximum: None,
                })
            },
            buffa::DecodeError::RecursionLimitExceeded => Self::recursion_limit(),
            error => Self {
                kind: DecodeErrorKind::Wire(error),
            },
        }
    }
}

#[cfg(test)]
mod tests;
