use super::{BinaryOperator, DecodeError};

/// A UUID-shaped value borrowed from a formula's cross-table metadata.
///
/// Numbers uses the four 32-bit words of `TSP.CFUUIDArchive` for table
/// references.  The words remain optional because native archives may carry
/// only an opaque/partial CFUUID; callers can use [`Self::is_complete`] before
/// looking the value up in their owner map.  [`Self::has_uuid_bytes`] retains
/// the presence of the optional raw UUID field even when that field is empty;
/// strict consumers can therefore distinguish the generated default shape
/// from a wire archive that carries contradictory or opaque UUID bytes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaRenderCfuuid {
    /// Whether the optional `CFUUIDArchive.uuid_bytes` field was present.
    pub has_uuid_bytes: bool,
    pub word0: Option<u32>,
    pub word1: Option<u32>,
    pub word2: Option<u32>,
    pub word3: Option<u32>,
}

impl FormulaRenderCfuuid {
    #[must_use]
    pub const fn is_complete(self) -> bool {
        self.word0.is_some() && self.word1.is_some() && self.word2.is_some() && self.word3.is_some()
    }
}

/// A required `TSP.UUID` value used by category-reference nodes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct FormulaRenderUuid {
    pub lower: u64,
    pub upper: u64,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaRenderAxis {
    pub coordinate: i32,
    pub absolute: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaRenderCoordinatePair {
    pub column: FormulaRenderAxis,
    pub row: FormulaRenderAxis,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaRenderLocalCellReference {
    pub row_handle: u32,
    pub column_handle: u32,
    pub row_is_sticky: u32,
    pub column_is_sticky: u32,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaRenderCrossTableCellReference {
    pub row_handle: u32,
    pub column_handle: u32,
    pub row_is_sticky: u32,
    pub column_is_sticky: u32,
    pub table_id: FormulaRenderCfuuid,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaRenderCrossTableExtra {
    pub table_id: FormulaRenderCfuuid,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaRenderCellReference {
    pub coordinates: Option<FormulaRenderCoordinatePair>,
    pub local: Option<FormulaRenderLocalCellReference>,
    pub cross_table: Option<FormulaRenderCrossTableCellReference>,
    pub cross_table_extra: Option<FormulaRenderCrossTableExtra>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaRenderStickyBits {
    pub begin_row_is_absolute: bool,
    pub begin_column_is_absolute: bool,
    pub end_row_is_absolute: bool,
    pub end_column_is_absolute: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaRenderRangeSummary {
    pub count: usize,
    pub first_begin: Option<i64>,
    pub first_end: Option<i64>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaRenderColonTract {
    pub relative_column: FormulaRenderRangeSummary,
    pub relative_row: FormulaRenderRangeSummary,
    pub absolute_column: FormulaRenderRangeSummary,
    pub absolute_row: FormulaRenderRangeSummary,
    pub preserve_rectangular: bool,
    pub sticky: FormulaRenderStickyBits,
    pub cross_table_extra: Option<FormulaRenderCrossTableExtra>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaRenderCategoryReference {
    pub group_by_uid: Option<FormulaRenderUuid>,
    pub column_uid: Option<FormulaRenderUuid>,
    pub absolute_group_uid: Option<FormulaRenderUuid>,
    pub relative_group_uid: Option<FormulaRenderUuid>,
    pub last_group_uid: Option<FormulaRenderUuid>,
    pub group_uid_count: usize,
}

/// Generated-free events emitted by the compatibility FormulaArchive reader.
///
/// Events are source ordered.  `BeginArray`/`EndArray` delimit the root AST
/// and every nested thunk array; a thunk has an additional pair of markers so
/// a caller can treat its nested result as one postfix operand.  All string
/// data is borrowed directly from the caller's archive bytes.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum FormulaRenderEvent<'source> {
    BeginArray {
        depth: u32,
    },
    EndArray,
    ThunkBegin,
    ThunkEnd,
    Binary(BinaryOperator),
    Negation,
    PlusSign,
    Percent,
    Number {
        value: f64,
    },
    String(&'source str),
    Boolean(bool),
    Token(bool),
    Date {
        value: f64,
    },
    Duration {
        value: f64,
    },
    EmptyArgument,
    Function {
        identifier: u32,
        argument_count: u32,
    },
    List {
        argument_count: u32,
    },
    Array {
        columns: u32,
        rows: u32,
    },
    UnknownFunction {
        name: Option<&'source str>,
        argument_count: u32,
    },
    CellReference(FormulaRenderCellReference),
    LocalCellReference(Option<FormulaRenderLocalCellReference>),
    CrossTableCellReference(Option<FormulaRenderCrossTableCellReference>),
    Colon,
    ColonWithUids,
    ColonTract(FormulaRenderColonTract),
    CategoryReference(Option<FormulaRenderCategoryReference>),
    ReferenceError,
    AppendWhitespace,
    PrependWhitespace,
    Ignored {
        raw_node_type: u32,
    },
}

/// Fallible sink for the generated-free compatibility event stream.
pub trait FormulaRenderVisitor {
    fn visit(&mut self, _event: FormulaRenderEvent<'_>) -> Result<(), DecodeError> {
        Ok(())
    }
}

impl FormulaRenderVisitor for () {}
