//! Strict scalar projection for Numbers table header/footer settings.
use buffa::DecodeOptions as BuffaDecodeOptions;
use litchi_iwa_protos::buffa_numbers_table_header_settings_generated::LitchiIwaProjection as projection;

use std::fmt;

mod rewrite;
use rewrite::known_field;
pub use rewrite::{
    PreparedTableHeaderSettingsRewrite, RewriteExecutionLimits, RewriteExecutionRequirements,
    RewriteOutput, prepare_table_header_settings_rewrite, rewrite_table_header_settings,
    rewrite_table_header_settings_extension, rewrite_table_header_settings_with_report,
};
#[cfg(test)]
use rewrite::{output_allocations, reserve_output};

mod wire;
use wire::{preflight_mode, skip, validate, varint};

const TABLE_ROWS_FIELD: u32 = 6;
const TABLE_COLUMNS_FIELD: u32 = 7;
const HEADER_ROWS_FIELD: u32 = 9;
const HEADER_COLUMNS_FIELD: u32 = 10;
const FOOTER_ROWS_FIELD: u32 = 11;
const HEADER_ROWS_FROZEN_FIELD: u32 = 12;
const HEADER_COLUMNS_FROZEN_FIELD: u32 = 13;
const REPEATING_HEADER_ROWS_FIELD: u32 = 29;
const REPEATING_HEADER_COLUMNS_FIELD: u32 = 32;
const MAX_RECURSION: u32 = 64;
/// Finite aggregate limits for one table-model payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    bytes: usize,
    fields: usize,
    work: usize,
    recursion: u32,
    output_bytes: usize,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}
impl DecodeOptions {
    #[must_use]
    pub const fn new(bytes: usize, fields: usize, work: usize, recursion: u32) -> Self {
        Self {
            bytes,
            fields,
            work,
            recursion,
            output_bytes: bytes,
            allocations: usize::MAX,
            retained_bytes: usize::MAX,
            scratch_bytes: usize::MAX,
        }
    }

    /// Build conservative finite limits from one known source payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self {
            bytes,
            fields: bytes.checked_mul(8).unwrap_or(usize::MAX).max(1),
            work: bytes.checked_mul(32).unwrap_or(usize::MAX).max(1),
            recursion: 8,
            output_bytes: bytes.checked_mul(2).unwrap_or(usize::MAX).max(1),
            allocations: usize::MAX,
            // The historical `for_source` constructor only bounded the
            // source/output wire axes.  Keep retained capacity unbounded here
            // for compatibility; callers that own an aggregate memory budget
            // can opt into an explicit ceiling with `with_max_retained_bytes`.
            retained_bytes: usize::MAX,
            scratch_bytes: bytes.checked_mul(8).unwrap_or(usize::MAX).max(1),
        }
    }

    /// Replace the aggregate candidate-output ceiling used by rewrites.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.output_bytes = maximum;
        self
    }

    /// Return the aggregate candidate-output ceiling.
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Replace the logical allocation ceiling used by rewrites.
    #[must_use]
    pub const fn with_max_allocations(mut self, maximum: usize) -> Self {
        self.allocations = maximum;
        self
    }

    /// Return the logical allocation ceiling used by rewrites.
    #[must_use]
    pub const fn max_allocations(self) -> usize {
        self.allocations
    }

    /// Replace the retained-candidate ceiling used by rewrites.
    #[must_use]
    pub const fn with_max_retained_bytes(mut self, maximum: usize) -> Self {
        self.retained_bytes = maximum;
        self
    }

    /// Return the retained-candidate ceiling used by rewrites.
    #[must_use]
    pub const fn max_retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Replace the scratch-byte ceiling used by rewrites.
    #[must_use]
    pub const fn with_max_scratch_bytes(mut self, maximum: usize) -> Self {
        self.scratch_bytes = maximum;
        self
    }

    /// Return the scratch-byte ceiling used by rewrites.
    #[must_use]
    pub const fn max_scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.bytes)
            .with_unknown_field_limit(0)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(self.bytes))
            .with_recursion_limit(self.recursion)
    }
}
/// Presence-preserving native header/footer settings; booleans are raw source facts.
/// Content-free byte or nesting limit observation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableHeaderSettingsSnapshot {
    rows: u32,
    columns: u32,
    header_rows: Option<u32>,
    header_columns: Option<u32>,
    footer_rows: Option<u32>,
    header_rows_frozen: Option<bool>,
    header_columns_frozen: Option<bool>,
    repeating_header_rows_enabled: Option<bool>,
    repeating_header_columns_enabled: Option<bool>,
}
impl TableHeaderSettingsSnapshot {
    #[must_use]
    pub const fn rows(self) -> u32 {
        self.rows
    }
    #[must_use]
    pub const fn columns(self) -> u32 {
        self.columns
    }
    #[must_use]
    pub const fn header_rows(self) -> Option<u32> {
        self.header_rows
    }
    #[must_use]
    pub const fn header_columns(self) -> Option<u32> {
        self.header_columns
    }
    #[must_use]
    pub const fn footer_rows(self) -> Option<u32> {
        self.footer_rows
    }
    #[must_use]
    pub const fn header_rows_frozen(self) -> Option<bool> {
        self.header_rows_frozen
    }
    #[must_use]
    pub const fn header_columns_frozen(self) -> Option<bool> {
        self.header_columns_frozen
    }
    #[must_use]
    pub const fn repeating_header_rows_enabled(self) -> Option<bool> {
        self.repeating_header_rows_enabled
    }
    #[must_use]
    pub const fn repeating_header_columns_enabled(self) -> Option<bool> {
        self.repeating_header_columns_enabled
    }

    /// Return a presence-preserving update containing all optional settings.
    #[must_use]
    pub const fn optional_write(self) -> TableHeaderSettingsWrite {
        TableHeaderSettingsWrite {
            header_rows: self.header_rows,
            header_columns: self.header_columns,
            footer_rows: self.footer_rows,
            header_rows_frozen: self.header_rows_frozen,
            header_columns_frozen: self.header_columns_frozen,
            repeating_header_rows_enabled: self.repeating_header_rows_enabled,
            repeating_header_columns_enabled: self.repeating_header_columns_enabled,
        }
    }
}

/// Presence-preserving values for the seven optional table-header fields.
///
/// `None` means that the corresponding protobuf field is absent in the
/// requested candidate.  Unknown fields and the required row/column fields
/// are never synthesized by this value; the wire rewrite copies them from the
/// source verbatim.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct TableHeaderSettingsWrite {
    pub header_rows: Option<u32>,
    pub header_columns: Option<u32>,
    pub footer_rows: Option<u32>,
    pub header_rows_frozen: Option<bool>,
    pub header_columns_frozen: Option<bool>,
    pub repeating_header_rows_enabled: Option<bool>,
    pub repeating_header_columns_enabled: Option<bool>,
}

impl TableHeaderSettingsWrite {
    /// Build a complete presence-preserving optional-field update.
    #[must_use]
    pub const fn new(
        header_rows: Option<u32>,
        header_columns: Option<u32>,
        footer_rows: Option<u32>,
        header_rows_frozen: Option<bool>,
        header_columns_frozen: Option<bool>,
        repeating_header_rows_enabled: Option<bool>,
        repeating_header_columns_enabled: Option<bool>,
    ) -> Self {
        Self {
            header_rows,
            header_columns,
            footer_rows,
            header_rows_frozen,
            header_columns_frozen,
            repeating_header_rows_enabled,
            repeating_header_columns_enabled,
        }
    }

    /// Build an update from a decoded snapshot.
    #[must_use]
    pub const fn from_snapshot(snapshot: TableHeaderSettingsSnapshot) -> Self {
        snapshot.optional_write()
    }
}

/// Compatibility spelling for callers that describe this value as an update.
pub type TableHeaderSettingsUpdate = TableHeaderSettingsWrite;

/// Compatibility spelling for callers that describe this value as a patch.
pub type TableHeaderSettingsPatch = TableHeaderSettingsWrite;
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum WireResourceLimit {
    Bytes { observed: usize, maximum: usize },
    Nesting { observed: u32, maximum: u32 },
}
/// Strict wire-preflight or private projection failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError(Kind);
#[derive(Debug, Clone, PartialEq, Eq)]
enum Kind {
    Wire(buffa::DecodeError),
    Resource(WireResourceLimit),
    Missing(&'static str),
    Duplicate(&'static str),
    NonCanonical(&'static str),
    Field { observed: usize, maximum: usize },
    Work { observed: usize, maximum: usize },
    Output { observed: usize, maximum: usize },
    Allocations { observed: usize, maximum: usize },
    Retained { observed: usize, maximum: usize },
    Scratch { observed: usize, maximum: usize },
    Allocation { amount: usize },
    Projection,
}
impl DecodeError {
    const fn resource(x: WireResourceLimit) -> Self {
        Self(Kind::Resource(x))
    }
    const fn missing(x: &'static str) -> Self {
        Self(Kind::Missing(x))
    }
    const fn duplicate(x: &'static str) -> Self {
        Self(Kind::Duplicate(x))
    }
    const fn noncanonical(x: &'static str) -> Self {
        Self(Kind::NonCanonical(x))
    }
    #[must_use]
    pub const fn wire_resource_limit(&self) -> Option<WireResourceLimit> {
        if let Kind::Resource(x) = self.0 {
            Some(x)
        } else {
            None
        }
    }
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        if let Kind::Missing(x) = self.0 {
            Some(x)
        } else {
            None
        }
    }
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        if let Kind::Duplicate(x) = self.0 {
            Some(x)
        } else {
            None
        }
    }
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        if let Kind::NonCanonical(x) = self.0 {
            Some(x)
        } else {
            None
        }
    }
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        if let Kind::Field { observed, maximum } = self.0 {
            Some((observed, maximum))
        } else {
            None
        }
    }
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        if let Kind::Work { observed, maximum } = self.0 {
            Some((observed, maximum))
        } else {
            None
        }
    }

    /// Return the exact candidate-output limit observation, when applicable.
    #[must_use]
    pub const fn output_limit_values(&self) -> Option<(usize, usize)> {
        if let Kind::Output { observed, maximum } = self.0 {
            Some((observed, maximum))
        } else {
            None
        }
    }

    /// Return the requested output allocation, when reservation failed.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        if let Kind::Allocation { amount } = self.0 {
            Some(amount)
        } else {
            None
        }
    }

    /// Return the logical allocation-limit observation, when applicable.
    #[must_use]
    pub const fn allocation_limit_values(&self) -> Option<(usize, usize)> {
        if let Kind::Allocations { observed, maximum } = self.0 {
            Some((observed, maximum))
        } else {
            None
        }
    }

    /// Return the retained-byte-limit observation, when applicable.
    #[must_use]
    pub const fn retained_limit_values(&self) -> Option<(usize, usize)> {
        if let Kind::Retained { observed, maximum } = self.0 {
            Some((observed, maximum))
        } else {
            None
        }
    }

    /// Return the scratch-byte-limit observation, when applicable.
    #[must_use]
    pub const fn scratch_limit_values(&self) -> Option<(usize, usize)> {
        if let Kind::Scratch { observed, maximum } = self.0 {
            Some((observed, maximum))
        } else {
            None
        }
    }
}
impl fmt::Display for DecodeError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.0 {
            Kind::Wire(x) => x.fmt(f),
            Kind::Resource(_) => f.write_str("Numbers table-header resource limit exceeded"),
            Kind::Missing(x) => write!(f, "missing required field {x}"),
            Kind::Duplicate(x) => write!(f, "duplicate singular field {x}"),
            Kind::NonCanonical(x) => write!(f, "non-canonical protobuf representation: {x}"),
            Kind::Field { observed, maximum } => {
                write!(f, "visited {observed} fields; maximum is {maximum}")
            },
            Kind::Work { observed, maximum } => {
                write!(f, "requires {observed} work bytes; maximum is {maximum}")
            },
            Kind::Output { observed, maximum } => {
                write!(f, "produced {observed} output bytes; maximum is {maximum}")
            },
            Kind::Allocations { observed, maximum } => {
                write!(f, "requires {observed} allocations; maximum is {maximum}")
            },
            Kind::Retained { observed, maximum } => {
                write!(f, "retains {observed} bytes; maximum is {maximum}")
            },
            Kind::Scratch { observed, maximum } => {
                write!(f, "requires {observed} scratch bytes; maximum is {maximum}")
            },
            Kind::Allocation { amount } => {
                write!(f, "cannot allocate table-header output for {amount} bytes")
            },
            Kind::Projection => f.write_str("strict preflight disagrees with Buffa projection"),
        }
    }
}
impl std::error::Error for DecodeError {}

/// Exact aggregate consumption for one table-header rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    input_bytes: usize,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
    changed: bool,
}

impl RewriteReport {
    /// Source payload bytes inspected before publication.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Exact candidate payload size measured before allocation.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Aggregate strict field visits across source, rewrite, and readback.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate strict wire work across the complete operation.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum nesting observed by strict source and candidate scans.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Number of fallible output reservations performed.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Candidate bytes retained by the rewrite output.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Scratch bytes reserved or logically traversed by the rewrite.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Whether any selected optional field changed.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}
impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        match error {
            buffa::DecodeError::MessageTooLarge | buffa::DecodeError::RecursionLimitExceeded => {
                Self(Kind::Projection)
            },
            other => Self(Kind::Wire(other)),
        }
    }
}

struct Budget {
    fields: usize,
    work: usize,
    max_fields: usize,
    max_work: usize,
    max_recursion: u32,
    max_depth: u32,
}
impl Budget {
    const fn new(options: DecodeOptions) -> Self {
        Self {
            fields: 0,
            work: 0,
            max_fields: options.fields,
            max_work: options.work,
            max_recursion: options.recursion,
            max_depth: 1,
        }
    }
    fn charge(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let observed = bytes
            .checked_mul(2)
            .and_then(|cost| self.work.checked_add(cost))
            .ok_or(DecodeError(Kind::Projection))?;
        if observed > self.max_work {
            return Err(DecodeError(Kind::Work {
                observed,
                maximum: self.max_work,
            }));
        }
        self.work = observed;
        Ok(())
    }
    fn field(&mut self) -> Result<(), DecodeError> {
        self.fields(1)
    }
    fn fields(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self
            .fields
            .checked_add(amount)
            .ok_or(DecodeError(Kind::Projection))?;
        if observed > self.max_fields {
            return Err(DecodeError(Kind::Field {
                observed,
                maximum: self.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }
    const fn nesting(&self) -> DecodeError {
        DecodeError::resource(WireResourceLimit::Nesting {
            observed: self.max_recursion.saturating_add(1),
            maximum: self.max_recursion,
        })
    }
}
/// Decode one `TST.TableModelArchive` header/footer scalar envelope without retaining raw IDs.
pub fn decode_table_header_settings(
    source: &[u8],
    o: DecodeOptions,
) -> Result<TableHeaderSettingsSnapshot, DecodeError> {
    validate(source, o)?;
    let mut b = Budget::new(o);
    decode_snapshot_with_budget(source, o, &mut b)
}

fn decode_snapshot_with_budget(
    source: &[u8],
    o: DecodeOptions,
    b: &mut Budget,
) -> Result<TableHeaderSettingsSnapshot, DecodeError> {
    decode_snapshot_with_budget_mode(source, o, b, true)
}

fn decode_snapshot_with_budget_mode(
    source: &[u8],
    o: DecodeOptions,
    b: &mut Budget,
    strict_unknown: bool,
) -> Result<TableHeaderSettingsSnapshot, DecodeError> {
    let strict = preflight_mode(source, o, b, strict_unknown)?;
    let v: projection::NumbersTableHeaderSettingsArchiveLazyView<'_> =
        o.buffa().decode_lazy_view(source)?;
    let projected = TableHeaderSettingsSnapshot {
        rows: v.number_of_rows,
        columns: v.number_of_columns,
        header_rows: v.number_of_header_rows,
        header_columns: v.number_of_header_columns,
        footer_rows: v.number_of_footer_rows,
        header_rows_frozen: v.header_rows_frozen,
        header_columns_frozen: v.header_columns_frozen,
        repeating_header_rows_enabled: v.repeating_header_rows_enabled,
        repeating_header_columns_enabled: v.repeating_header_columns_enabled,
    };
    if projected != strict {
        return Err(DecodeError(Kind::Projection));
    }
    Ok(strict)
}

#[cfg(test)]
mod tests;
