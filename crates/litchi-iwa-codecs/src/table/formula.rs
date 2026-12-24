//! Strict generated-free streaming reader for the table-local scalar formula subset.

use core::{fmt, mem::size_of, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod write;
pub use write::{
    FormulaWriteAxis, FormulaWriteAxisReference, FormulaWriteCellReference, FormulaWriteContext,
    FormulaWriteDependencyLimits, FormulaWriteDependencyVisitor, FormulaWriteNode,
    FormulaWriteOwnerUid, FormulaWritePlan, FormulaWritePrecedent, FormulaWriteRange,
    FormulaWriteReport, FormulaWriteRequirements,
};

mod category;
pub use category::FormulaWriteCategoryReference;
use category::{
    CATEGORY_TRANSLATION_FLAGS, category_archive_len, category_payload, contains_category,
};

mod registry;
pub use registry::{
    FormulaReadRegistryPlan, FormulaReadRegistryRequirements, ResolvedFormulaReadRegistry,
    ResolvedFormulaWriteOwner, execute_resolved_formula_read_registry_plan,
    plan_resolved_formula_read_registry,
};
use registry::{ReadResolution, validate_read_resolution};

mod events;
pub use events::{
    FormulaRenderAxis, FormulaRenderCategoryReference, FormulaRenderCellReference,
    FormulaRenderCfuuid, FormulaRenderColonTract, FormulaRenderCoordinatePair,
    FormulaRenderCrossTableCellReference, FormulaRenderCrossTableExtra, FormulaRenderEvent,
    FormulaRenderLocalCellReference, FormulaRenderRangeSummary, FormulaRenderStickyBits,
    FormulaRenderUuid, FormulaRenderVisitor,
};

mod read;
use read::validate_context;
pub use read::{
    decode_formula_archive_for_render, decode_formula_archive_with_visitor,
    decode_resolved_formula_archive_with_visitor, inspect_formula_archive,
    inspect_formula_dependencies_with_visitor, inspect_resolved_formula_dependencies_with_visitor,
};

mod plan;
pub use plan::{
    encode_formula_archive, execute_formula_archive_plan,
    execute_formula_archive_plan_with_visitor, plan_formula_archive, plan_resolved_formula_archive,
};

mod validation;
pub use validation::is_deferred_argument;
use validation::{
    ThunkStack, WriteTarget, resolved_target, validate_cell_endpoint, validate_owner_entries,
    validate_write_context, validate_write_node, validate_write_requirements,
};

mod measure;
use measure::{
    absolute_range_len, cfuuid_len, colon_tract_len, cross_extra_len, encoded_axis_len,
    encoded_write_node_len_in, length_delimited_field_len, relative_range_len, sticky_len,
    varint_field_len, whole_axis_tract_len, wire_node_requirements, write_node_kind,
};

mod precedents;
use precedents::{emit_formula_dependencies, formula_dependency_counts, lowered_axis};

mod decimal;
use decimal::{formula_decimal128_parts, matches_formula_decimal};

mod encode;
use encode::{encode_write_node_in, put_key, put_varint, reserve_formula_output};

mod readback;
#[cfg(test)]
use readback::validate_canonical_write_node;
use readback::{
    decode_range_pair, validate_canonical_formula_output, validate_colon_shape,
    validate_cross_extra, validate_sticky, validate_whole_axis_shape,
};

mod render;
use render::{
    canonical_render_int32, canonical_render_sint32, canonical_render_u32, decode_render_archive,
};

mod render_references;
use render_references::{
    parse_render_axis, parse_render_category, parse_render_colon, parse_render_cross_cell,
    parse_render_cross_extra, parse_render_local, parse_render_node_auxiliary, parse_render_sticky,
    parse_render_uuid,
};

mod nodes;
use nodes::{DecodeMode, NodeFields, decode_formula, field_bit, is_schema_known_node_field};

mod resolved;
use resolved::{classify_resolved_node, decode_cross_uid, decode_resolved_colon};

mod scalar;
pub use scalar::{BranchLiteral, LiteralIf, inspect_literal_if, may_end_in_literal_if};
use scalar::{classify_node, decode_axis, resolve};

mod wire;
use wire::{
    Budget, Field, checked, malformed, next_field, present, require, required, set_once, singular,
    strict_utf8, validate_unmodeled_field, varint_len, zigzag_encode_32, zigzag32,
};

const MAX_DEPTH: u32 = 32;
/// The compatibility renderer historically accepted deeply nested thunk
/// arrays through Buffa's recursive message decoder.  Keep its ceiling
/// independent from the compact evaluator's deliberately smaller depth.
const MAX_RENDER_DEPTH: u32 = 256;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const DECIMAL128_EXPONENT_BIAS: i32 = 0x1820;
const DECIMAL128_COEFFICIENT_BITS: u32 = 113;
const DECIMAL128_SIGN_BIT: u32 = 127;

/// Finite aggregate policy for both the preflight and callback passes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_bytes: usize,
    max_fields: usize,
    max_work: usize,
    recursion_limit: u32,
    max_nodes: usize,
    max_owner_entries: usize,
    max_text_bytes: usize,
    allow_opaque_unknown_fields: bool,
    allow_unknown_functions: bool,
    render_recursion_limit: u32,
    render_mode: bool,
}

impl DecodeOptions {
    #[must_use]
    pub const fn new(
        max_bytes: usize,
        max_fields: usize,
        max_work: usize,
        recursion_limit: u32,
        max_nodes: usize,
        max_text_bytes: usize,
    ) -> Self {
        Self {
            max_bytes,
            max_fields,
            max_work,
            recursion_limit,
            max_nodes,
            max_owner_entries: max_nodes,
            max_text_bytes,
            allow_opaque_unknown_fields: false,
            allow_unknown_functions: false,
            render_recursion_limit: MAX_RENDER_DEPTH,
            render_mode: false,
        }
    }

    /// Set the independent ceiling for resolved formula-owner registry entries.
    ///
    /// Formula AST nodes and owner-registry entries are separate bounded
    /// resources: a one-node scalar formula may still need a multi-owner
    /// registry when it is authored in a workbook with several formula
    /// owners.
    #[must_use]
    pub const fn with_max_owner_entries(mut self, maximum: usize) -> Self {
        self.max_owner_entries = maximum;
        self
    }

    /// Permit unknown, canonically framed fields to remain opaque while the
    /// known scalar formula projection is evaluated. Strict callers keep the
    /// default rejection behavior; compatibility adapters opt in explicitly.
    #[must_use]
    pub const fn with_opaque_unknown_fields(mut self, allow: bool) -> Self {
        self.allow_opaque_unknown_fields = allow;
        self
    }

    /// Permit unknown function identifiers to reach the caller's bounded
    /// compatibility renderer. Strict dependency/evaluator callers retain
    /// the default refusal behavior.
    #[must_use]
    pub const fn with_unknown_functions(mut self, allow: bool) -> Self {
        self.allow_unknown_functions = allow;
        self
    }

    /// Set the independent recursion ceiling used by the compatibility
    /// renderer.  The evaluator keeps using the constructor's
    /// `recursion_limit`; render callers can therefore preserve legacy thunk
    /// depth without widening the compact scalar path.
    #[must_use]
    pub const fn with_render_recursion_limit(mut self, limit: u32) -> Self {
        self.render_recursion_limit = limit;
        self
    }
    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_bytes)
            .with_unknown_field_limit(self.max_fields)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(self.max_bytes))
            .with_recursion_limit(self.recursion_limit)
    }

    const fn for_render(self) -> Self {
        Self {
            render_mode: true,
            ..self
        }
    }
}

/// Caller-authorized table-local formula context.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaContext {
    owner: u32,
    host_row: u32,
    host_column: u32,
    rows: u32,
    columns: u32,
}

impl FormulaContext {
    #[must_use]
    pub const fn new(owner: u32, host_row: u32, host_column: u32, rows: u32, columns: u32) -> Self {
        Self {
            owner,
            host_row,
            host_column,
            rows,
            columns,
        }
    }
}

/// Supported postfix binary operator.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BinaryOperator {
    Add,
    Subtract,
    Multiply,
    Divide,
    Power,
    Concatenate,
    GreaterThan,
    GreaterThanOrEqual,
    LessThan,
    LessThanOrEqual,
    Equal,
    NotEqual,
}

/// One validated table-local cell coordinate.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellCoordinate {
    row: u32,
    column: u32,
}

impl CellCoordinate {
    #[must_use]
    pub const fn row(self) -> u32 {
        self.row
    }
    #[must_use]
    pub const fn column(self) -> u32 {
        self.column
    }
}

/// One source-ordered evaluator node.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FormulaNode {
    Binary(BinaryOperator),
    Negation,
    PlusSign,
    Percent,
    Function {
        identifier: u32,
        argument_count: u32,
    },
    Number {
        bits: u64,
    },
    Boolean(bool),
    Empty,
    Token(bool),
    LocalCell {
        coordinate: CellCoordinate,
        row_is_sticky: u32,
        column_is_sticky: u32,
    },
    /// A local `CELL_REFERENCE_NODE` carries the same resolved coordinate as
    /// [`FormulaNode::LocalCell`], but stores its sticky bits in the nested
    /// row/column coordinate messages.  Keeping a distinct variant preserves
    /// the existing `CellReference` shape for callers while allowing the
    /// generated-free renderer to retain `$` markers losslessly.
    LocalCellReference {
        coordinate: CellCoordinate,
        row_is_sticky: bool,
        column_is_sticky: bool,
    },
    CellReference {
        coordinate: CellCoordinate,
    },
    /// One table-local colon tract after bounded coordinate resolution.
    LocalRange {
        top: u32,
        left: u32,
        bottom: u32,
        right: u32,
        begin_row_is_sticky: bool,
        begin_column_is_sticky: bool,
        end_row_is_sticky: bool,
        end_column_is_sticky: bool,
        whole_rows: bool,
        whole_columns: bool,
    },
    ResolvedCellReference {
        owner: u32,
        coordinate: CellCoordinate,
    },
    ResolvedRange {
        owner: u32,
        top: u32,
        left: u32,
        bottom: u32,
        right: u32,
        whole_rows: bool,
        whole_columns: bool,
    },
    Colon,
    ColonWithUids,
    AppendWhitespace,
    PrependWhitespace,
}

/// Return whether a node kind is representable by the compact scalar visitor.
///
/// The scalar path is intentionally limited to table-local expression shapes.
/// Text, date/duration metadata, arrays/lists/thunks, and owner-bearing or
/// cross-axis references stay on the generated compatibility path until their
/// complete native shape has a lossless visitor representation. In particular,
/// this predicate must agree with the Numbers extractor's admission gate: a
/// `true` result promises that the compact visitor can render every node in
/// the archive without asking the generated AST decoder for a fallback.
#[must_use]
pub const fn is_scalar_visitor_node_type(node_type: u32) -> bool {
    matches!(node_type, 1..=18 | 22 | 23 | 27 | 29 | 32 | 33 | 45)
}

/// Owner-aware local precedent emitted beside a reference node.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct LocalPrecedent {
    owner: u32,
    coordinate: CellCoordinate,
    uid: Option<FormulaWriteOwnerUid>,
}

/// Canonical table-local node that the scalar evaluator cannot execute.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct UnsupportedLocal {
    node_type: u32,
    function_identifier: Option<u32>,
}

impl UnsupportedLocal {
    #[must_use]
    pub const fn node_type(self) -> u32 {
        self.node_type
    }
    #[must_use]
    pub const fn function_identifier(self) -> Option<u32> {
        self.function_identifier
    }
}

impl LocalPrecedent {
    #[must_use]
    pub const fn owner(self) -> u32 {
        self.owner
    }
    #[must_use]
    pub const fn coordinate(self) -> CellCoordinate {
        self.coordinate
    }

    /// The cross-table owner UID when this precedent came from a mapped
    /// owner-bearing archive node. Local precedents return `None`.
    #[must_use]
    pub const fn uid(self) -> Option<FormulaWriteOwnerUid> {
        self.uid
    }
}

/// Fallible source-order sink. Observations must be discarded on decode error.
pub trait FormulaVisitor {
    fn visit_node(&mut self, _node: FormulaNode) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_precedent(&mut self, _precedent: LocalPrecedent) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_range(&mut self, _range: FormulaWriteRange) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_text(&mut self, _value: &str) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_unsupported_local(&mut self, _node: UnsupportedLocal) -> Result<(), DecodeError> {
        Ok(())
    }
}

impl FormulaVisitor for () {}

/// Dependency-only sink. Supported evaluator nodes are intentionally omitted.
pub trait FormulaDependencyVisitor {
    fn visit_precedent(&mut self, _precedent: LocalPrecedent) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_range(&mut self, _range: FormulaWriteRange) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_node(&mut self, _node: FormulaNode) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_text(&mut self, _value: &str) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_unsupported_local(&mut self, _node: UnsupportedLocal) -> Result<(), DecodeError> {
        Ok(())
    }
}

impl FormulaDependencyVisitor for () {}

/// Exact successful aggregate report.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    bytes: usize,
    fields: usize,
    work: usize,
    max_depth: u32,
    text_bytes: usize,
    node_count: usize,
    precedent_count: usize,
    range_count: usize,
    evaluator_supported: bool,
    unsupported_local_count: usize,
    allocations: usize,
}

macro_rules! accessors {
    ($(($name:ident, $ty:ty)),+ $(,)?) => {$(
        #[must_use]
        pub const fn $name(self) -> $ty { self.$name }
    )+};
}

impl DecodeReport {
    accessors!(
        (bytes, usize),
        (fields, usize),
        (work, usize),
        (max_depth, u32),
        (text_bytes, usize),
        (node_count, usize),
        (precedent_count, usize),
        (range_count, usize),
        (evaluator_supported, bool),
        (unsupported_local_count, usize),
        (allocations, usize)
    );
}

/// Typed aggregate refusal.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DecodeLimit {
    Bytes { observed: usize, maximum: usize },
    Fields { observed: usize, maximum: usize },
    Work { observed: usize, maximum: usize },
    Nesting { observed: u32, maximum: u32 },
    Nodes { observed: usize, maximum: usize },
    Owners { observed: usize, maximum: usize },
    Text { observed: usize, maximum: usize },
    Allocation { requested: usize },
}

/// Content-free malformed or unsupported classification.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum InvalidReason {
    MalformedWire,
    MissingRequired,
    DuplicateField,
    UnexpectedField,
    InvalidCoordinate,
    UnsupportedFormula,
    ExternalOwner,
    InvalidPostfix,
    InvalidScalar,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    limit: Option<DecodeLimit>,
    reason: Option<InvalidReason>,
}

impl DecodeError {
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        self.limit
    }
    #[must_use]
    pub const fn invalid_reason(&self) -> Option<InvalidReason> {
        self.reason
    }
    /// Construct an allocation refusal for a caller-owned streaming visitor.
    ///
    /// The decoder itself never allocates for formula traversal, but visitors
    /// may use this classification when they retain a bounded source-order
    /// projection. Keeping the constructor here avoids exposing the internal
    /// error representation to downstream adapters.
    #[must_use]
    pub const fn allocation(requested: usize) -> Self {
        Self::limited(DecodeLimit::Allocation { requested })
    }
    const fn invalid(reason: InvalidReason) -> Self {
        Self {
            limit: None,
            reason: Some(reason),
        }
    }
    const fn limited(limit: DecodeLimit) -> Self {
        Self {
            limit: Some(limit),
            reason: None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("invalid or unsupported FormulaArchive")
    }
}

impl std::error::Error for DecodeError {}

#[cfg(test)]
use litchi_iwa_protos::buffa_formula_generated::LitchiIwaFormulaProjection as projection;
#[cfg(test)]
mod tests;
