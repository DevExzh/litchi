//! Strict generated-free Numbers formula dependency projections.
//!
//! Repeated dependency records are streamed through a caller visitor. Hidden
//! Buffa views provide borrowed parity only after the canonical handwritten
//! pass has validated every selected envelope with one aggregate budget.

use core::fmt;

use crate::table::cells::storage as wire;

mod engine;
pub use engine::{
    decode_calculation_engine, decode_calculation_engine_with_report,
    decode_calculation_engine_with_visitor, decode_dependency_tracker,
    decode_dependency_tracker_with_report, decode_dependency_tracker_with_visitor,
    decode_formula_owner_dependencies, decode_formula_owner_dependencies_with_report,
    decode_formula_owner_dependencies_with_visitor, decode_formula_owner_dependency_facts,
    decode_formula_owner_dependency_facts_with_report,
    decode_formula_owner_dependency_facts_with_visitor,
};

mod records;
pub use records::{
    decode_cell_record, decode_cell_record_tile, decode_cell_record_tile_with_report,
    decode_cell_record_tile_with_visitor, decode_cell_record_with_report,
    decode_cell_record_with_visitor, decode_expanded_edges, decode_expanded_edges_with_report,
    decode_expanded_edges_with_visitor, decode_from_to_range, decode_from_to_range_with_report,
    decode_range_back_dependency, decode_range_back_dependency_with_report,
    decode_range_precedents_tile, decode_range_precedents_tile_with_report,
    decode_range_precedents_tile_with_visitor,
};
use records::{decode_cell_record_in, decode_range_back_dependency_in};

mod coordinates;
use coordinates::decode_cfuuid_in;
pub use coordinates::{
    decode_cell_coordinate, decode_cell_coordinate_with_report, decode_internal_range_reference,
    decode_internal_range_reference_with_report, decode_range_reference,
    decode_range_reference_with_report,
};
use coordinates::{
    decode_cell_coordinate_in, decode_cell_rect_in, decode_internal_range_reference_in,
    decode_range_coordinate_in, decode_range_reference_in, decode_uuid,
};

mod inbound;
mod removal;

pub use inbound::{
    FormulaDependencyFact, FormulaOwnerInternalDependencyFact, FormulaOwnerInternalDependencyKind,
    FormulaOwnerUuidDependencyFact, FormulaOwnerUuidDependencyKind,
};

pub use removal::{
    CalculationEngineOwnerRemovalPlan, CellRecordTileEdgesRemovalPlan,
    FormulaDependencyRewriteReport, FormulaDependencyRewriteRequirements,
    FormulaOwnerCellEdgesRemovalPlan, execute_calculation_engine_owner_removal,
    execute_cell_record_tile_edges_removal, execute_formula_owner_cell_edges_removal,
    prepare_calculation_engine_owner_removal, prepare_cell_record_tile_edges_removal,
    prepare_formula_owner_cell_edges_removal, rewrite_calculation_engine_owner_removal,
    rewrite_cell_record_tile_edges, rewrite_formula_owner_cell_edges,
};

pub use wire::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, ReferenceRecord, ReferenceSnapshot,
};

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct UuidSnapshot {
    lower: u64,
    upper: u64,
}
impl UuidSnapshot {
    #[must_use]
    pub const fn lower(self) -> u64 {
        self.lower
    }
    #[must_use]
    pub const fn upper(self) -> u64 {
        self.upper
    }
}

/// Presence-preserving canonical `TSP.CFUUIDArchive` identity.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct CfuuidSnapshot<'source> {
    uuid_bytes: Option<&'source [u8]>,
    words: [Option<u32>; 4],
}
impl<'source> CfuuidSnapshot<'source> {
    #[must_use]
    pub const fn uuid_bytes(self) -> Option<&'source [u8]> {
        self.uuid_bytes
    }
    #[must_use]
    pub const fn words(self) -> [Option<u32>; 4] {
        self.words
    }
}

/// Exact optional forms of a native cell coordinate.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellCoordinateSnapshot {
    packed_data: Option<u32>,
    column: Option<u32>,
    row: Option<u32>,
}
impl CellCoordinateSnapshot {
    #[must_use]
    pub const fn packed_data(self) -> Option<u32> {
        self.packed_data
    }
    #[must_use]
    pub const fn column(self) -> Option<u32> {
        self.column
    }
    #[must_use]
    pub const fn row(self) -> Option<u32> {
        self.row
    }
}

/// Presence-preserving rectangle size; absent dimensions have native default 1.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ColumnRowSizeSnapshot {
    num_columns: Option<u32>,
    num_rows: Option<u32>,
}
impl ColumnRowSizeSnapshot {
    #[must_use]
    pub const fn num_columns(self) -> Option<u32> {
        self.num_columns
    }
    #[must_use]
    pub const fn num_rows(self) -> Option<u32> {
        self.num_rows
    }
}

/// Typed tiled-range rectangle.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellRectSnapshot {
    origin: CellCoordinateSnapshot,
    size: ColumnRowSizeSnapshot,
}
impl CellRectSnapshot {
    #[must_use]
    pub const fn origin(self) -> CellCoordinateSnapshot {
        self.origin
    }
    #[must_use]
    pub const fn size(self) -> ColumnRowSizeSnapshot {
        self.size
    }
}

/// Exact inclusive coordinate rectangle.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RangeCoordinateSnapshot {
    top_left_column: u32,
    top_left_row: u32,
    bottom_right_column: u32,
    bottom_right_row: u32,
}
impl RangeCoordinateSnapshot {
    #[must_use]
    pub const fn top_left_column(self) -> u32 {
        self.top_left_column
    }
    #[must_use]
    pub const fn top_left_row(self) -> u32 {
        self.top_left_row
    }
    #[must_use]
    pub const fn bottom_right_column(self) -> u32 {
        self.bottom_right_column
    }
    #[must_use]
    pub const fn bottom_right_row(self) -> u32 {
        self.bottom_right_row
    }
}

/// Table-identified range dependency.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct RangeReferenceSnapshot<'source> {
    table_id: CfuuidSnapshot<'source>,
    range: RangeCoordinateSnapshot,
}
impl<'source> RangeReferenceSnapshot<'source> {
    #[must_use]
    pub const fn table_id(self) -> CfuuidSnapshot<'source> {
        self.table_id
    }
    #[must_use]
    pub const fn range(self) -> RangeCoordinateSnapshot {
        self.range
    }
}

/// Internal-owner range dependency.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct InternalRangeReferenceSnapshot {
    owner_id: u32,
    range: RangeCoordinateSnapshot,
}
impl InternalRangeReferenceSnapshot {
    #[must_use]
    pub const fn owner_id(self) -> u32 {
        self.owner_id
    }
    #[must_use]
    pub const fn range(self) -> RangeCoordinateSnapshot {
        self.range
    }
}

/// One source-ordered scalar from the five parallel expanded-edge arrays.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ExpandedEdgeComponent {
    kind: ExpandedEdgeKind,
    index: usize,
    value: u32,
}
impl ExpandedEdgeComponent {
    #[must_use]
    pub const fn kind(self) -> ExpandedEdgeKind {
        self.kind
    }
    #[must_use]
    pub const fn index(self) -> usize {
        self.index
    }
    #[must_use]
    pub const fn value(self) -> u32 {
        self.value
    }
}

/// Canonical expanded-edge array identity.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ExpandedEdgeKind {
    LocalRow,
    LocalColumn,
    ExternalRow,
    ExternalColumn,
    InternalOwner,
}

/// Validated cardinalities of the parallel expanded-edge arrays.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ExpandedEdgesSnapshot {
    local: usize,
    external: usize,
}
impl ExpandedEdgesSnapshot {
    #[must_use]
    pub const fn local(self) -> usize {
        self.local
    }
    #[must_use]
    pub const fn external(self) -> usize {
        self.external
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub struct CalculationEngineSnapshot<'source> {
    base_date_1904: Option<bool>,
    dependency_tracker: &'source [u8],
    named_reference_manager: Option<ReferenceSnapshot>,
    remote_data_store: Option<ReferenceSnapshot>,
    header_name_manager: Option<ReferenceSnapshot>,
    refs_to_dirty: Option<ReferenceSnapshot>,
}
impl<'source> CalculationEngineSnapshot<'source> {
    #[must_use]
    pub const fn base_date_1904(self) -> Option<bool> {
        self.base_date_1904
    }
    #[must_use]
    pub const fn dependency_tracker(self) -> &'source [u8] {
        self.dependency_tracker
    }
    #[must_use]
    pub const fn named_reference_manager(self) -> Option<ReferenceSnapshot> {
        self.named_reference_manager
    }
    #[must_use]
    pub const fn remote_data_store(self) -> Option<ReferenceSnapshot> {
        self.remote_data_store
    }
    #[must_use]
    pub const fn header_name_manager(self) -> Option<ReferenceSnapshot> {
        self.header_name_manager
    }
    #[must_use]
    pub const fn refs_to_dirty(self) -> Option<ReferenceSnapshot> {
        self.refs_to_dirty
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub struct DependencyTrackerSnapshot<'source> {
    owner_id_map: Option<&'source [u8]>,
    number_of_formulas: Option<u64>,
}
impl<'source> DependencyTrackerSnapshot<'source> {
    #[must_use]
    pub const fn owner_id_map(self) -> Option<&'source [u8]> {
        self.owner_id_map
    }
    #[must_use]
    pub const fn number_of_formulas(self) -> Option<u64> {
        self.number_of_formulas
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub struct FormulaOwnerDependenciesSnapshot<'source> {
    formula_owner_uid: UuidSnapshot,
    internal_formula_owner_id: u32,
    owner_kind: Option<u32>,
    cell_dependencies: Option<&'source [u8]>,
    range_dependencies: Option<&'source [u8]>,
    volatile_dependencies: Option<&'source [u8]>,
    spanning_column_dependencies: Option<&'source [u8]>,
    spanning_row_dependencies: Option<&'source [u8]>,
    whole_owner_dependencies: Option<&'source [u8]>,
    cell_errors: Option<&'source [u8]>,
    formula_owner: Option<ReferenceSnapshot>,
    base_owner_uid: Option<UuidSnapshot>,
    tiled_cell_dependencies: Option<&'source [u8]>,
    uuid_references: Option<&'source [u8]>,
    tiled_range_dependencies: Option<&'source [u8]>,
    spill_range_sizes: Option<&'source [u8]>,
}

macro_rules! owner_accessors {
    ($(($name:ident, $ty:ty)),+ $(,)?) => {$(
        #[must_use]
        pub const fn $name(self) -> $ty { self.$name }
    )+};
}
impl<'source> FormulaOwnerDependenciesSnapshot<'source> {
    owner_accessors!(
        (formula_owner_uid, UuidSnapshot),
        (internal_formula_owner_id, u32),
        (owner_kind, Option<u32>),
        (cell_dependencies, Option<&'source [u8]>),
        (range_dependencies, Option<&'source [u8]>),
        (volatile_dependencies, Option<&'source [u8]>),
        (spanning_column_dependencies, Option<&'source [u8]>),
        (spanning_row_dependencies, Option<&'source [u8]>),
        (whole_owner_dependencies, Option<&'source [u8]>),
        (cell_errors, Option<&'source [u8]>),
        (formula_owner, Option<ReferenceSnapshot>),
        (base_owner_uid, Option<UuidSnapshot>),
        (tiled_cell_dependencies, Option<&'source [u8]>),
        (uuid_references, Option<&'source [u8]>),
        (tiled_range_dependencies, Option<&'source [u8]>),
        (spill_range_sizes, Option<&'source [u8]>)
    );
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub struct CellRecordSnapshot<'source> {
    column: u32,
    row: u32,
    dirty_self_plus_precedents_count: Option<u64>,
    is_in_a_cycle: Option<bool>,
    has_calculated_precedents: Option<bool>,
    expanded_edges: Option<&'source [u8]>,
    expanded_edges_snapshot: Option<ExpandedEdgesSnapshot>,
}
impl<'source> CellRecordSnapshot<'source> {
    #[must_use]
    pub const fn column(self) -> u32 {
        self.column
    }
    #[must_use]
    pub const fn row(self) -> u32 {
        self.row
    }
    #[must_use]
    pub const fn dirty_self_plus_precedents_count(self) -> Option<u64> {
        self.dirty_self_plus_precedents_count
    }
    #[must_use]
    pub const fn is_in_a_cycle(self) -> Option<bool> {
        self.is_in_a_cycle
    }
    #[must_use]
    pub const fn has_calculated_precedents(self) -> Option<bool> {
        self.has_calculated_precedents
    }
    #[must_use]
    pub const fn expanded_edges(self) -> Option<&'source [u8]> {
        self.expanded_edges
    }
    #[must_use]
    pub const fn expanded_edges_snapshot(self) -> Option<ExpandedEdgesSnapshot> {
        self.expanded_edges_snapshot
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellRecordTileSnapshot {
    internal_owner_id: u32,
    tile_column_begin: u32,
    tile_row_begin: u32,
}
impl CellRecordTileSnapshot {
    #[must_use]
    pub const fn internal_owner_id(self) -> u32 {
        self.internal_owner_id
    }
    #[must_use]
    pub const fn tile_column_begin(self) -> u32 {
        self.tile_column_begin
    }
    #[must_use]
    pub const fn tile_row_begin(self) -> u32 {
        self.tile_row_begin
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub struct RangeBackDependencySnapshot<'source> {
    cell_coord_row: u32,
    cell_coord_column: u32,
    range_reference: Option<&'source [u8]>,
    internal_range_reference: Option<&'source [u8]>,
    decoded_range_reference: Option<RangeReferenceSnapshot<'source>>,
    decoded_internal_range_reference: Option<InternalRangeReferenceSnapshot>,
}
impl<'source> RangeBackDependencySnapshot<'source> {
    #[must_use]
    pub const fn cell_coord_row(self) -> u32 {
        self.cell_coord_row
    }
    #[must_use]
    pub const fn cell_coord_column(self) -> u32 {
        self.cell_coord_column
    }
    #[must_use]
    pub const fn range_reference(self) -> Option<&'source [u8]> {
        self.range_reference
    }
    #[must_use]
    pub const fn internal_range_reference(self) -> Option<&'source [u8]> {
        self.internal_range_reference
    }
    #[must_use]
    pub const fn decoded_range_reference(self) -> Option<RangeReferenceSnapshot<'source>> {
        self.decoded_range_reference
    }
    #[must_use]
    pub const fn decoded_internal_range_reference(self) -> Option<InternalRangeReferenceSnapshot> {
        self.decoded_internal_range_reference
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RangePrecedentsTileSnapshot {
    to_owner_id: u32,
}
impl RangePrecedentsTileSnapshot {
    #[must_use]
    pub const fn to_owner_id(self) -> u32 {
        self.to_owner_id
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub struct FromToRangeSnapshot<'source> {
    from_coord: &'source [u8],
    refers_to_rect: &'source [u8],
    decoded_from_coord: CellCoordinateSnapshot,
    decoded_refers_to_rect: CellRectSnapshot,
}
impl<'source> FromToRangeSnapshot<'source> {
    #[must_use]
    pub const fn from_coord(self) -> &'source [u8] {
        self.from_coord
    }
    #[must_use]
    pub const fn refers_to_rect(self) -> &'source [u8] {
        self.refers_to_rect
    }
    #[must_use]
    pub const fn decoded_from_coord(self) -> CellCoordinateSnapshot {
        self.decoded_from_coord
    }
    #[must_use]
    pub const fn decoded_refers_to_rect(self) -> CellRectSnapshot {
        self.decoded_refers_to_rect
    }
}

macro_rules! impl_redacted_debug {
    ($($snapshot:ident),+ $(,)?) => {$(
        impl fmt::Debug for $snapshot<'_> {
            fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
                formatter.write_str(concat!(stringify!($snapshot), " { payloads: <redacted> }"))
            }
        }
    )+};
}

impl_redacted_debug!(
    CfuuidSnapshot,
    RangeReferenceSnapshot,
    CalculationEngineSnapshot,
    DependencyTrackerSnapshot,
    FormulaOwnerDependenciesSnapshot,
    CellRecordSnapshot,
    RangeBackDependencySnapshot,
    FromToRangeSnapshot,
);

/// Streaming dependency hooks. Default methods retain no input-width state.
///
/// A callback receives a fully validated record, but enclosing validation and
/// Buffa parity may still fail afterwards. Successful callbacks are not rolled
/// back by the codec. Callers must stage mutations until the decode returns
/// `Ok`, or supply an explicit reversible rollback discipline.
pub trait DependencyVisitor {
    /// Visit one exact inbound dependency fact from a typed formula-owner
    /// dependency envelope. The default is intentionally empty so existing
    /// visitors remain source-compatible as new dependency families gain
    /// borrowed projections.
    fn visit_formula_dependency_fact(
        &mut self,
        _fact: FormulaDependencyFact,
    ) -> Result<(), DecodeError> {
        Ok(())
    }

    /// Visit one internal-owner inbound dependency. This forwards through the
    /// generic fact hook so callers may override either level of the API.
    fn visit_formula_owner_internal_dependency(
        &mut self,
        fact: FormulaOwnerInternalDependencyFact,
    ) -> Result<(), DecodeError> {
        self.visit_formula_dependency_fact(FormulaDependencyFact::InternalOwner(fact))
    }

    /// Visit one owner-UUID inbound dependency. Nested table/UUID references
    /// retain both UUIDs in the borrowed fact when the native envelope has
    /// them.
    fn visit_formula_owner_uuid_dependency(
        &mut self,
        fact: FormulaOwnerUuidDependencyFact,
    ) -> Result<(), DecodeError> {
        self.visit_formula_dependency_fact(FormulaDependencyFact::OwnerUuid(fact))
    }

    fn visit_formula_owner_dependency(
        &mut self,
        _reference: ReferenceRecord<'_>,
    ) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_tiled_cell_dependency(
        &mut self,
        _reference: ReferenceRecord<'_>,
    ) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_tiled_range_dependency(
        &mut self,
        _reference: ReferenceRecord<'_>,
    ) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_cell_record(&mut self, _record: CellRecordSnapshot<'_>) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_range_back_dependency(
        &mut self,
        _record: RangeBackDependencySnapshot<'_>,
    ) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_from_to_range(&mut self, _record: FromToRangeSnapshot<'_>) -> Result<(), DecodeError> {
        Ok(())
    }
    fn visit_expanded_edge_component(
        &mut self,
        _component: ExpandedEdgeComponent,
    ) -> Result<(), DecodeError> {
        Ok(())
    }
}
impl DependencyVisitor for () {}

fn unique_raw<'source>(
    slot: &mut Option<&'source [u8]>,
    value: &'source [u8],
) -> Result<&'source [u8], DecodeError> {
    if slot.is_some() {
        return Err(DecodeError::invalid());
    }
    *slot = Some(value);
    Ok(value)
}

fn set_once<T>(slot: &mut Option<T>, value: T) -> Result<(), DecodeError> {
    if slot.is_some() {
        return Err(DecodeError::invalid());
    }
    *slot = Some(value);
    Ok(())
}

#[cfg(test)]
mod tests;
