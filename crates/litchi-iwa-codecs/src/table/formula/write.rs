use super::{
    BinaryOperator, DecodeError, FormulaWriteCategoryReference, ResolvedFormulaWriteOwner, fmt,
};

/// One already-lowered coordinate in a canonical cell-reference node.
///
/// Relative coordinates are deltas from the formula host. Absolute
/// coordinates are zero-based table positions. Resolution and table-bound
/// validation remain the responsibility of the Numbers semantic adapter,
/// before it creates this archive-boundary value.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaWriteAxis {
    pub(super) coordinate: i32,
    pub(super) absolute: bool,
}

/// Resolved native formula-owner UID. Construction from the two canonical
/// 64-bit UUID halves keeps CFUUID word ordering inside this archive boundary.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub struct FormulaWriteOwnerUid {
    pub(super) lower: u64,
    pub(super) upper: u64,
}

impl FormulaWriteOwnerUid {
    #[must_use]
    pub const fn from_halves(lower: u64, upper: u64) -> Self {
        Self { lower, upper }
    }

    #[must_use]
    pub const fn lower(self) -> u64 {
        self.lower
    }

    #[must_use]
    pub const fn upper(self) -> u64 {
        self.upper
    }
}

/// One semantic cell endpoint resolved to a concrete table before lowering.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaWriteCellReference {
    pub(super) row: u32,
    pub(super) column: u32,
    pub(super) row_absolute: bool,
    pub(super) column_absolute: bool,
}

impl FormulaWriteCellReference {
    #[must_use]
    pub const fn new(row: u32, column: u32, row_absolute: bool, column_absolute: bool) -> Self {
        Self {
            row,
            column,
            row_absolute,
            column_absolute,
        }
    }
}

/// One semantic whole-row/whole-column endpoint.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaWriteAxisReference {
    pub(super) index: u32,
    pub(super) absolute: bool,
}

impl FormulaWriteAxisReference {
    #[must_use]
    pub const fn new(index: u32, absolute: bool) -> Self {
        Self { index, absolute }
    }
}

/// Local host geometry and CalculationEngine owner resolved by Numbers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaWriteContext {
    pub(super) internal_owner: u32,
    pub(super) host_row: u32,
    pub(super) host_column: u32,
    pub(super) rows: u32,
    pub(super) columns: u32,
}

impl FormulaWriteContext {
    #[must_use]
    pub const fn new(
        internal_owner: u32,
        host_row: u32,
        host_column: u32,
        rows: u32,
        columns: u32,
    ) -> Self {
        Self {
            internal_owner,
            host_row,
            host_column,
            rows,
            columns,
        }
    }
}

impl FormulaWriteAxis {
    #[must_use]
    pub const fn new(coordinate: i32, absolute: bool) -> Self {
        Self {
            coordinate,
            absolute,
        }
    }

    #[must_use]
    pub const fn coordinate(self) -> i32 {
        self.coordinate
    }

    #[must_use]
    pub const fn is_absolute(self) -> bool {
        self.absolute
    }
}

/// Borrowed postfix node accepted by the strict canonical formula writer.
///
/// This is an archive-boundary lowering type, not the public Numbers formula
/// vocabulary. Higher layers privately resolve cross-table owners before
/// constructing the resolved reference variants below. A pivot category is
/// resolved by the caller against the group-by model.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum FormulaWriteNode<'text> {
    Number(f64),
    Text(&'text str),
    Boolean(bool),
    CellReference {
        column: FormulaWriteAxis,
        row: FormulaWriteAxis,
    },
    ResolvedCellReference {
        owner: Option<FormulaWriteOwnerUid>,
        reference: FormulaWriteCellReference,
    },
    ResolvedRange {
        owner: Option<FormulaWriteOwnerUid>,
        start: FormulaWriteCellReference,
        end: FormulaWriteCellReference,
    },
    WholeRows {
        owner: Option<FormulaWriteOwnerUid>,
        start: FormulaWriteAxisReference,
        end: FormulaWriteAxisReference,
    },
    WholeColumns {
        owner: Option<FormulaWriteOwnerUid>,
        start: FormulaWriteAxisReference,
        end: FormulaWriteAxisReference,
    },
    Binary(BinaryOperator),
    Negation,
    Percent,
    Function {
        identifier: u32,
        argument_count: u32,
    },
    Range,
    /// Open one deferred argument after the condition or selector.
    BeginThunk,
    /// Close a deferred argument containing one complete expression.
    EndThunk,
    /// An absolute pivot-category aggregate reference.
    CategoryReference(FormulaWriteCategoryReference),
}

/// Exact resources computed without allocating an output buffer.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaWriteRequirements {
    pub(super) output_bytes: usize,
    pub(super) ast_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) nodes: usize,
    pub(super) text_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) precedent_count: usize,
    pub(super) range_count: usize,
}

impl FormulaWriteRequirements {
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }
    #[must_use]
    pub const fn ast_bytes(self) -> usize {
        self.ast_bytes
    }
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }
    #[must_use]
    pub const fn nodes(self) -> usize {
        self.nodes
    }
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
    #[must_use]
    pub const fn precedent_count(self) -> usize {
        self.precedent_count
    }
    #[must_use]
    pub const fn range_count(self) -> usize {
        self.range_count
    }
}

/// Opaque validated formula plan borrowing the caller-authoritative nodes.
pub struct FormulaWritePlan<'nodes, 'text> {
    pub(super) nodes: &'nodes [FormulaWriteNode<'text>],
    pub(super) context: Option<FormulaWriteContext>,
    pub(super) owners: &'nodes [ResolvedFormulaWriteOwner],
    pub(super) requirements: FormulaWriteRequirements,
}

impl fmt::Debug for FormulaWritePlan<'_, '_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("FormulaWritePlan")
            .field("requirements", &self.requirements)
            .field("nodes", &"<redacted>")
            .finish()
    }
}

impl FormulaWritePlan<'_, '_> {
    #[must_use]
    pub const fn requirements(&self) -> FormulaWriteRequirements {
        self.requirements
    }
}

/// Successful canonical formula-write report.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaWriteReport {
    pub(super) requirements: FormulaWriteRequirements,
}

impl FormulaWriteReport {
    #[must_use]
    pub const fn requirements(self) -> FormulaWriteRequirements {
        self.requirements
    }
}

/// One exact CalculationEngine precedent derived from resolved formula nodes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaWritePrecedent {
    pub(super) internal_owner: u32,
    pub(super) row: u32,
    pub(super) column: u32,
}

impl FormulaWritePrecedent {
    #[must_use]
    pub const fn internal_owner(self) -> u32 {
        self.internal_owner
    }
    #[must_use]
    pub const fn row(self) -> u32 {
        self.row
    }
    #[must_use]
    pub const fn column(self) -> u32 {
        self.column
    }
}

/// One logical range emitted separately from its expanded interior facts.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaWriteRange {
    pub(super) internal_owner: u32,
    pub(super) top: u32,
    pub(super) left: u32,
    pub(super) bottom: u32,
    pub(super) right: u32,
}

impl FormulaWriteRange {
    #[must_use]
    pub const fn internal_owner(self) -> u32 {
        self.internal_owner
    }
    #[must_use]
    pub const fn top(self) -> u32 {
        self.top
    }
    #[must_use]
    pub const fn left(self) -> u32 {
        self.left
    }
    #[must_use]
    pub const fn bottom(self) -> u32 {
        self.bottom
    }
    #[must_use]
    pub const fn right(self) -> u32 {
        self.right
    }
}

/// Fallible sink for preflighted formula dependency facts. Observations must
/// be discarded if execution returns an error.
pub trait FormulaWriteDependencyVisitor {
    fn visit_precedent(&mut self, _precedent: FormulaWritePrecedent) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_range(&mut self, _range: FormulaWriteRange) -> Result<(), DecodeError> {
        Ok(())
    }
}

impl FormulaWriteDependencyVisitor for () {}

/// Independent ceilings for dependency facts derived from range expansion.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaWriteDependencyLimits {
    pub(super) max_precedents: usize,
    pub(super) max_ranges: usize,
}

impl FormulaWriteDependencyLimits {
    #[must_use]
    pub const fn new(max_precedents: usize, max_ranges: usize) -> Self {
        Self {
            max_precedents,
            max_ranges,
        }
    }
}
