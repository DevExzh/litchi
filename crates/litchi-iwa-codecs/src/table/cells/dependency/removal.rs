//! Bounded, source-authoritative rewrites for formula-owner removal.
//!
//! The package editors own graph discovery and archive mutation.  This
//! module only understands the three dependency payload transitions that are
//! needed after a formula-owner family has been selected: removing owner
//! references from a calculation engine, pruning inline cell edges, and
//! pruning the same edges from a cell-record tile.  Every rewrite starts with
//! the borrowed strict projection and verifies the resulting bytes with that
//! projection before publishing them to a package.

use super::*;

mod owners;
use owners::{assemble_calculation_engine_owner_removal, measure_calculation_engine_output};

mod edges;
use edges::{rewrite_cell_record_tile_edges_inner, rewrite_formula_owner_cell_edges_inner};

mod wire_edit;
use wire_edit::{
    FieldAction, append_varint, copy_bytes, encoded_length_delimited_field_length,
    encoded_varint_field_length, patch_or_append_varint, rewrite_length_delimited_path,
    rewrite_message,
};

/// Accounting for one source-preserving dependency rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaDependencyRewriteReport {
    source: DecodeReport,
    result: DecodeReport,
    output_bytes: usize,
    removed_values: usize,
    rewrite_work_bytes: usize,
}

impl FormulaDependencyRewriteReport {
    /// Aggregate source validation consumption.
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }

    /// Aggregate result validation consumption.
    #[must_use]
    pub const fn result(self) -> DecodeReport {
        self.result
    }

    /// Encoded output size after the rewrite.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Number of owner references, map entries, or expanded-edge tuples
    /// removed by the rewrite.
    #[must_use]
    pub const fn removed_values(self) -> usize {
        self.removed_values
    }

    /// Finite source-copy/rewrite work charged by the prepared operation.
    #[must_use]
    pub const fn rewrite_work_bytes(self) -> usize {
        self.rewrite_work_bytes
    }
}

/// Resource requirements known before a rewrite output is allocated.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaDependencyRewriteRequirements {
    source: DecodeReport,
    result_fields: usize,
    result_max_depth: u32,
    result_references: usize,
    result_reference_bytes: usize,
    result_text_bytes: usize,
    output_bytes: usize,
    rewrite_work_bytes: usize,
}

impl FormulaDependencyRewriteRequirements {
    /// Aggregate source validation consumption.
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }

    /// Conservative result field count checked before candidate allocation.
    #[must_use]
    pub const fn result_fields(self) -> usize {
        self.result_fields
    }

    /// Conservative result nesting depth checked before candidate allocation.
    #[must_use]
    pub const fn result_max_depth(self) -> u32 {
        self.result_max_depth
    }

    /// Conservative result reference count checked before candidate allocation.
    #[must_use]
    pub const fn result_references(self) -> usize {
        self.result_references
    }

    /// Conservative result reference bytes checked before candidate allocation.
    #[must_use]
    pub const fn result_reference_bytes(self) -> usize {
        self.result_reference_bytes
    }

    /// Conservative result text bytes checked before candidate allocation.
    #[must_use]
    pub const fn result_text_bytes(self) -> usize {
        self.result_text_bytes
    }

    /// Exact output bytes for the engine rewrite, or the source-size upper
    /// bound for edge pruning (edge pruning never grows a payload).
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Finite rewrite work upper bound.
    #[must_use]
    pub const fn rewrite_work_bytes(self) -> usize {
        self.rewrite_work_bytes
    }
}

/// Prepared calculation-engine owner removal borrowing the source payload.
pub struct CalculationEngineOwnerRemovalPlan<'source> {
    source: &'source [u8],
    owner_ids: Vec<u64>,
    internal_owner_ids: Vec<u32>,
    formula_count: u64,
    preparation_work_bytes: usize,
    requirements: FormulaDependencyRewriteRequirements,
}

impl fmt::Debug for CalculationEngineOwnerRemovalPlan<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("CalculationEngineOwnerRemovalPlan")
            .field("requirements", &self.requirements)
            .field("owner_ids", &"<redacted>")
            .field("internal_owner_ids", &"<redacted>")
            .field("formula_count", &self.formula_count)
            .finish()
    }
}

impl CalculationEngineOwnerRemovalPlan<'_> {
    /// Return the finite requirements computed by preparation.
    #[must_use]
    pub const fn requirements(&self) -> FormulaDependencyRewriteRequirements {
        self.requirements
    }
}

/// Prepared inline FormulaOwner cell-edge pruning borrowing the source.
pub struct FormulaOwnerCellEdgesRemovalPlan<'source> {
    source: &'source [u8],
    removed_internal_owner_ids: Vec<u32>,
    preparation_work_bytes: usize,
    requirements: FormulaDependencyRewriteRequirements,
}

impl fmt::Debug for FormulaOwnerCellEdgesRemovalPlan<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("FormulaOwnerCellEdgesRemovalPlan")
            .field("requirements", &self.requirements)
            .field("removed_internal_owner_ids", &"<redacted>")
            .finish()
    }
}

impl FormulaOwnerCellEdgesRemovalPlan<'_> {
    /// Return the finite requirements computed by preparation.
    #[must_use]
    pub const fn requirements(&self) -> FormulaDependencyRewriteRequirements {
        self.requirements
    }
}

/// Prepared CellRecordTile edge pruning borrowing the source.
pub struct CellRecordTileEdgesRemovalPlan<'source> {
    source: &'source [u8],
    removed_internal_owner_ids: Vec<u32>,
    preparation_work_bytes: usize,
    requirements: FormulaDependencyRewriteRequirements,
}

impl fmt::Debug for CellRecordTileEdgesRemovalPlan<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("CellRecordTileEdgesRemovalPlan")
            .field("requirements", &self.requirements)
            .field("removed_internal_owner_ids", &"<redacted>")
            .finish()
    }
}

impl CellRecordTileEdgesRemovalPlan<'_> {
    /// Return the finite requirements computed by preparation.
    #[must_use]
    pub const fn requirements(&self) -> FormulaDependencyRewriteRequirements {
        self.requirements
    }
}

/// One aggregate ceiling for every validation, search, scratch-copy, and
/// output-copy pass made by a prepared rewrite.  The regular codec budget is
/// intentionally scoped to one message; this ledger closes the gap created by
/// a rewrite's several bounded nested passes.
#[derive(Debug, Clone, Copy)]
struct WorkBudget {
    maximum: usize,
    observed: usize,
}

#[derive(Default)]
struct InternalOwnerEdgeCount {
    count: usize,
}

// The scan multiplier is a fixed envelope for execution-only passes.  It is
// deliberately independent of the number of dependency records: each nested
// message is a disjoint slice of the root payload, and every strict decoder
// charges at most two message visits for a slice.  The engine execution fits
// within 27 root-sized units (root/tracker/map/reference/patch scans and
// copies, owner-entry and reference validation, plus source/result strict
// validation); the two edge paths fit within 18 units (three path scans and
// copies, expanded-edge staging, and source/result validation).  Four units of
// headroom cover envelope re-encoding and fixed bookkeeping. Membership
// searches are charged separately from this source-sized envelope.
const EXECUTION_SCAN_PASSES: usize = 32;

impl DependencyVisitor for InternalOwnerEdgeCount {
    fn visit_expanded_edge_component(
        &mut self,
        component: ExpandedEdgeComponent,
    ) -> Result<(), DecodeError> {
        if component.kind() == ExpandedEdgeKind::InternalOwner {
            self.count = self.count.checked_add(1).ok_or_else(DecodeError::invalid)?;
        }
        Ok(())
    }
}

impl WorkBudget {
    const fn new(maximum: usize) -> Self {
        Self {
            maximum,
            observed: 0,
        }
    }

    fn charge(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self
            .observed
            .checked_add(amount)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.maximum {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed,
                maximum: self.maximum,
            }));
        }
        self.observed = observed;
        Ok(())
    }

    fn charge_report(&mut self, report: DecodeReport) -> Result<(), DecodeError> {
        self.charge(report.work_bytes())
    }

    const fn observed(self) -> usize {
        self.observed
    }
}

fn begin_scan(
    source: &[u8],
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<wire::Budget, DecodeError> {
    let mut budget = wire::Budget::new(source, options)?;
    budget.message(source, 1)?;
    // Reserve the full raw scan before a rewrite candidate can allocate.
    work.charge(source.len())?;
    Ok(budget)
}

fn finish_scan(
    work: &mut WorkBudget,
    budget: wire::Budget,
    source_bytes: usize,
) -> Result<(), DecodeError> {
    let report = budget.report();
    let nested_work = report
        .work_bytes()
        .checked_sub(source_bytes)
        .ok_or_else(DecodeError::invalid)?;
    work.charge(nested_work)
}

/// Prepare a calculation-engine owner-family removal.
pub fn prepare_calculation_engine_owner_removal<'source>(
    source: &'source [u8],
    owner_ids: &[u64],
    internal_owner_ids: &[u32],
    formula_count: u64,
    options: DecodeOptions,
) -> Result<CalculationEngineOwnerRemovalPlan<'source>, DecodeError> {
    let mut work = WorkBudget::new(options.max_work_bytes);
    let (engine, source_report) = decode_calculation_engine_with_report(source, options)?;
    work.charge_report(source_report)?;
    let (tracker, tracker_report) =
        decode_dependency_tracker_with_report(engine.dependency_tracker(), options)?;
    work.charge_report(tracker_report)?;
    let previous_count = tracker.number_of_formulas().unwrap_or_default();
    previous_count
        .checked_sub(formula_count)
        .ok_or_else(DecodeError::invalid)?;

    validate_target_width(
        owner_ids.len(),
        internal_owner_ids.len(),
        options,
        &mut work,
    )?;
    let owner_ids = copy_sorted_ids(owner_ids, &mut work)?;
    let internal_owner_ids = copy_sorted_ids(internal_owner_ids, &mut work)?;
    let (output_bytes, membership_queries) = measure_calculation_engine_output(
        source,
        &owner_ids,
        &internal_owner_ids,
        formula_count,
        options,
        &mut work,
    )?;
    let execution_work_bytes = execution_work_upper_bound(
        source.len(),
        output_bytes,
        owner_ids.len().saturating_add(internal_owner_ids.len()),
        membership_queries,
        EXECUTION_SCAN_PASSES,
    )?;
    let preparation_work_bytes = work.observed();
    let total_work_bytes = preparation_work_bytes
        .checked_add(execution_work_bytes)
        .ok_or_else(DecodeError::invalid)?;
    enforce_work(total_work_bytes, options)?;
    let result_fields = source_report
        .fields()
        .checked_add(1)
        .ok_or_else(DecodeError::invalid)?;
    let requirements = requirements(
        source_report,
        result_fields,
        output_bytes,
        total_work_bytes,
        options,
    )?;
    Ok(CalculationEngineOwnerRemovalPlan {
        source,
        owner_ids,
        internal_owner_ids,
        formula_count,
        preparation_work_bytes,
        requirements,
    })
}

/// Execute a prepared calculation-engine owner-family removal.
pub fn execute_calculation_engine_owner_removal(
    plan: CalculationEngineOwnerRemovalPlan<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, FormulaDependencyRewriteReport), DecodeError> {
    enforce_requirements(plan.requirements, options)?;
    if plan.preparation_work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: plan.preparation_work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    let mut work = WorkBudget::new(options.max_work_bytes - plan.preparation_work_bytes);
    let (data, removed_values) = assemble_calculation_engine_owner_removal(
        plan.source,
        &plan.owner_ids,
        &plan.internal_owner_ids,
        plan.formula_count,
        options,
        &mut work,
    )?;
    if data.len() != plan.requirements.output_bytes {
        return Err(DecodeError::invalid());
    }
    let (_, result) = decode_calculation_engine_with_report(&data, options)?;
    work.charge_report(result)?;
    if work.observed() > plan.requirements.rewrite_work_bytes - plan.preparation_work_bytes {
        return Err(DecodeError::invalid());
    }
    Ok((
        data,
        FormulaDependencyRewriteReport {
            source: plan.requirements.source,
            result,
            output_bytes: plan.requirements.output_bytes,
            removed_values,
            rewrite_work_bytes: plan.requirements.rewrite_work_bytes,
        },
    ))
}

/// Prepare and execute a calculation-engine owner-family removal in one
/// bounded operation.
pub fn rewrite_calculation_engine_owner_removal(
    source: &[u8],
    owner_ids: &[u64],
    internal_owner_ids: &[u32],
    formula_count: u64,
    options: DecodeOptions,
) -> Result<(Vec<u8>, FormulaDependencyRewriteReport), DecodeError> {
    execute_calculation_engine_owner_removal(
        prepare_calculation_engine_owner_removal(
            source,
            owner_ids,
            internal_owner_ids,
            formula_count,
            options,
        )?,
        options,
    )
}

/// Prepare inline FormulaOwner cell-edge pruning.
pub fn prepare_formula_owner_cell_edges_removal<'source>(
    source: &'source [u8],
    removed_internal_owner_ids: &[u32],
    options: DecodeOptions,
) -> Result<FormulaOwnerCellEdgesRemovalPlan<'source>, DecodeError> {
    let mut work = WorkBudget::new(options.max_work_bytes);
    let mut edge_count = InternalOwnerEdgeCount::default();
    let (_, source_report) =
        decode_formula_owner_dependencies_with_visitor(source, options, &mut edge_count)?;
    work.charge_report(source_report)?;
    validate_target_width(0, removed_internal_owner_ids.len(), options, &mut work)?;
    let removed_internal_owner_ids = copy_sorted_ids(removed_internal_owner_ids, &mut work)?;
    let preparation_work_bytes = work.observed();
    let execution_work_bytes = execution_work_upper_bound(
        source.len(),
        source.len(),
        removed_internal_owner_ids.len(),
        edge_count.count,
        EXECUTION_SCAN_PASSES,
    )?;
    let total_work_bytes = preparation_work_bytes
        .checked_add(execution_work_bytes)
        .ok_or_else(DecodeError::invalid)?;
    enforce_work(total_work_bytes, options)?;
    let requirements = requirements(
        source_report,
        source_report.fields(),
        source.len(),
        total_work_bytes,
        options,
    )?;
    Ok(FormulaOwnerCellEdgesRemovalPlan {
        source,
        removed_internal_owner_ids,
        preparation_work_bytes,
        requirements,
    })
}

/// Execute prepared inline FormulaOwner cell-edge pruning.
pub fn execute_formula_owner_cell_edges_removal(
    plan: FormulaOwnerCellEdgesRemovalPlan<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, FormulaDependencyRewriteReport), DecodeError> {
    enforce_requirements(plan.requirements, options)?;
    if plan.preparation_work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: plan.preparation_work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    let mut work = WorkBudget::new(options.max_work_bytes - plan.preparation_work_bytes);
    let (data, removed_values) = rewrite_formula_owner_cell_edges_inner(
        plan.source,
        &plan.removed_internal_owner_ids,
        options,
        &mut work,
    )?;
    if data.len() > plan.requirements.output_bytes {
        return Err(DecodeError::invalid());
    }
    let output_bytes = data.len();
    let (_, result) = decode_formula_owner_dependencies_with_report(&data, options)?;
    work.charge_report(result)?;
    if work.observed()
        > plan
            .requirements
            .rewrite_work_bytes
            .checked_sub(plan.preparation_work_bytes)
            .ok_or_else(DecodeError::invalid)?
    {
        return Err(DecodeError::invalid());
    }
    Ok((
        data,
        FormulaDependencyRewriteReport {
            source: plan.requirements.source,
            result,
            output_bytes,
            removed_values,
            rewrite_work_bytes: plan.requirements.rewrite_work_bytes,
        },
    ))
}

/// Prepare and execute inline FormulaOwner cell-edge pruning in one bounded
/// operation.
pub fn rewrite_formula_owner_cell_edges(
    source: &[u8],
    removed_internal_owner_ids: &[u32],
    options: DecodeOptions,
) -> Result<(Vec<u8>, FormulaDependencyRewriteReport), DecodeError> {
    execute_formula_owner_cell_edges_removal(
        prepare_formula_owner_cell_edges_removal(source, removed_internal_owner_ids, options)?,
        options,
    )
}

/// Prepare CellRecordTile expanded-edge pruning.
pub fn prepare_cell_record_tile_edges_removal<'source>(
    source: &'source [u8],
    removed_internal_owner_ids: &[u32],
    options: DecodeOptions,
) -> Result<CellRecordTileEdgesRemovalPlan<'source>, DecodeError> {
    let mut work = WorkBudget::new(options.max_work_bytes);
    let mut edge_count = InternalOwnerEdgeCount::default();
    let (_, source_report) =
        decode_cell_record_tile_with_visitor(source, options, &mut edge_count)?;
    work.charge_report(source_report)?;
    validate_target_width(0, removed_internal_owner_ids.len(), options, &mut work)?;
    let removed_internal_owner_ids = copy_sorted_ids(removed_internal_owner_ids, &mut work)?;
    let preparation_work_bytes = work.observed();
    let execution_work_bytes = execution_work_upper_bound(
        source.len(),
        source.len(),
        removed_internal_owner_ids.len(),
        edge_count.count,
        EXECUTION_SCAN_PASSES,
    )?;
    let total_work_bytes = preparation_work_bytes
        .checked_add(execution_work_bytes)
        .ok_or_else(DecodeError::invalid)?;
    enforce_work(total_work_bytes, options)?;
    let requirements = requirements(
        source_report,
        source_report.fields(),
        source.len(),
        total_work_bytes,
        options,
    )?;
    Ok(CellRecordTileEdgesRemovalPlan {
        source,
        removed_internal_owner_ids,
        preparation_work_bytes,
        requirements,
    })
}

/// Execute prepared CellRecordTile expanded-edge pruning.
pub fn execute_cell_record_tile_edges_removal(
    plan: CellRecordTileEdgesRemovalPlan<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, FormulaDependencyRewriteReport), DecodeError> {
    enforce_requirements(plan.requirements, options)?;
    if plan.preparation_work_bytes > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: plan.preparation_work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    let mut work = WorkBudget::new(options.max_work_bytes - plan.preparation_work_bytes);
    let (data, removed_values) = rewrite_cell_record_tile_edges_inner(
        plan.source,
        &plan.removed_internal_owner_ids,
        options,
        &mut work,
    )?;
    if data.len() > plan.requirements.output_bytes {
        return Err(DecodeError::invalid());
    }
    let output_bytes = data.len();
    let (_, result) = decode_cell_record_tile_with_report(&data, options)?;
    work.charge_report(result)?;
    if work.observed()
        > plan
            .requirements
            .rewrite_work_bytes
            .checked_sub(plan.preparation_work_bytes)
            .ok_or_else(DecodeError::invalid)?
    {
        return Err(DecodeError::invalid());
    }
    Ok((
        data,
        FormulaDependencyRewriteReport {
            source: plan.requirements.source,
            result,
            output_bytes,
            removed_values,
            rewrite_work_bytes: plan.requirements.rewrite_work_bytes,
        },
    ))
}

/// Prepare and execute CellRecordTile expanded-edge pruning in one bounded
/// operation.
pub fn rewrite_cell_record_tile_edges(
    source: &[u8],
    removed_internal_owner_ids: &[u32],
    options: DecodeOptions,
) -> Result<(Vec<u8>, FormulaDependencyRewriteReport), DecodeError> {
    execute_cell_record_tile_edges_removal(
        prepare_cell_record_tile_edges_removal(source, removed_internal_owner_ids, options)?,
        options,
    )
}

fn requirements(
    source: DecodeReport,
    result_fields: usize,
    output_bytes: usize,
    rewrite_work_bytes: usize,
    options: DecodeOptions,
) -> Result<FormulaDependencyRewriteRequirements, DecodeError> {
    if source.source_bytes() > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: source.source_bytes(),
            maximum: options.max_message_bytes,
        }));
    }
    if output_bytes > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: output_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    if result_fields > options.max_fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: result_fields,
            maximum: options.max_fields,
        }));
    }
    if source.max_depth() > options.recursion_limit {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: source.max_depth(),
            maximum: options.recursion_limit,
        }));
    }
    if source.references() > options.max_references {
        return Err(DecodeError::limited(DecodeLimit::References {
            observed: source.references(),
            maximum: options.max_references,
        }));
    }
    if source.text_bytes() > options.max_text_bytes {
        return Err(DecodeError::limited(DecodeLimit::Text {
            observed: source.text_bytes(),
            maximum: options.max_text_bytes,
        }));
    }
    Ok(FormulaDependencyRewriteRequirements {
        source,
        result_fields,
        result_max_depth: source.max_depth(),
        result_references: source.references(),
        result_reference_bytes: source.reference_bytes(),
        result_text_bytes: source.text_bytes(),
        output_bytes,
        rewrite_work_bytes,
    })
}

fn enforce_requirements(
    requirements: FormulaDependencyRewriteRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if requirements.source.source_bytes() > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: requirements.source.source_bytes(),
            maximum: options.max_message_bytes,
        }));
    }
    if requirements.output_bytes > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: requirements.output_bytes,
            maximum: options.max_message_bytes,
        }));
    }
    if requirements.source.fields() > options.max_fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: requirements.source.fields(),
            maximum: options.max_fields,
        }));
    }
    if requirements.result_fields > options.max_fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: requirements.result_fields,
            maximum: options.max_fields,
        }));
    }
    if requirements.source.max_depth() > options.recursion_limit
        || requirements.result_max_depth > options.recursion_limit
    {
        let observed = requirements
            .source
            .max_depth()
            .max(requirements.result_max_depth);
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed,
            maximum: options.recursion_limit,
        }));
    }
    if requirements.source.references() > options.max_references
        || requirements.result_references > options.max_references
    {
        let observed = requirements
            .source
            .references()
            .max(requirements.result_references);
        return Err(DecodeError::limited(DecodeLimit::References {
            observed,
            maximum: options.max_references,
        }));
    }
    if requirements.source.reference_bytes() > options.max_message_bytes
        || requirements.result_reference_bytes > options.max_message_bytes
    {
        let observed = requirements
            .source
            .reference_bytes()
            .max(requirements.result_reference_bytes);
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed,
            maximum: options.max_message_bytes,
        }));
    }
    if requirements.source.text_bytes() > options.max_text_bytes
        || requirements.result_text_bytes > options.max_text_bytes
    {
        let observed = requirements
            .source
            .text_bytes()
            .max(requirements.result_text_bytes);
        return Err(DecodeError::limited(DecodeLimit::Text {
            observed,
            maximum: options.max_text_bytes,
        }));
    }
    enforce_work(requirements.rewrite_work_bytes, options)?;
    Ok(())
}

fn enforce_work(observed: usize, options: DecodeOptions) -> Result<(), DecodeError> {
    if observed > options.max_work_bytes {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed,
            maximum: options.max_work_bytes,
        }));
    }
    Ok(())
}

fn validate_target_width(
    owner_ids: usize,
    internal_owner_ids: usize,
    options: DecodeOptions,
    work: &mut WorkBudget,
) -> Result<(), DecodeError> {
    let observed = owner_ids
        .checked_add(internal_owner_ids)
        .ok_or_else(DecodeError::invalid)?;
    if observed > options.max_fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed,
            maximum: options.max_fields,
        }));
    }
    work.charge(observed)?;
    Ok(())
}

fn copy_sorted_ids<T: Copy + Ord>(
    source: &[T],
    work: &mut WorkBudget,
) -> Result<Vec<T>, DecodeError> {
    work.charge(source.len())?;
    let mut output = Vec::new();
    output.try_reserve_exact(source.len()).map_err(|_| {
        DecodeError::limited(DecodeLimit::Allocation {
            requested: source.len(),
        })
    })?;
    output.extend_from_slice(source);
    output.sort_unstable();
    output.dedup();
    work.charge(sort_work(source.len())?)?;
    Ok(output)
}

fn contains_u64(values: &[u64], value: u64, work: &mut WorkBudget) -> Result<bool, DecodeError> {
    work.charge(search_work(values.len())?)?;
    Ok(values.binary_search(&value).is_ok())
}

fn contains_u32(values: &[u32], value: u32, work: &mut WorkBudget) -> Result<bool, DecodeError> {
    work.charge(search_work(values.len())?)?;
    Ok(values.binary_search(&value).is_ok())
}

fn sort_work(length: usize) -> Result<usize, DecodeError> {
    length
        .checked_mul(ceil_log2(length.saturating_add(1)))
        .ok_or_else(DecodeError::invalid)
}

fn search_work(length: usize) -> Result<usize, DecodeError> {
    ceil_log2(length.saturating_add(1))
        .checked_add(1)
        .ok_or_else(DecodeError::invalid)
}

fn ceil_log2(value: usize) -> usize {
    if value <= 1 {
        0
    } else {
        usize::BITS as usize - (value - 1).leading_zeros() as usize
    }
}

fn execution_work_upper_bound(
    source_bytes: usize,
    output_bytes: usize,
    target_count: usize,
    membership_queries: usize,
    scan_multiplier: usize,
) -> Result<usize, DecodeError> {
    let scans = source_bytes
        .checked_mul(scan_multiplier)
        .ok_or_else(DecodeError::invalid)?;
    let searches = membership_queries
        .checked_mul(search_work(target_count)?)
        .ok_or_else(DecodeError::invalid)?;
    scans
        .checked_add(searches)
        .and_then(|value| value.checked_add(output_bytes))
        .ok_or_else(DecodeError::invalid)
}

#[cfg(test)]
mod tests;
