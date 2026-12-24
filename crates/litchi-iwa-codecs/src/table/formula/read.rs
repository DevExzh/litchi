use super::{
    Budget, DecodeError, DecodeMode, DecodeOptions, DecodeReport, FormulaContext,
    FormulaDependencyVisitor, FormulaNode, FormulaRenderVisitor, FormulaVisitor,
    FormulaWriteContext, FormulaWriteRange, InvalidReason, LocalPrecedent,
    ResolvedFormulaReadRegistry, UnsupportedLocal, decode_formula, decode_render_archive,
    validate_read_resolution,
};

/// Strict allocation-free inspection for sizing an evaluator stack before
/// requesting callbacks. Its report covers this one complete validation pass.
pub fn inspect_formula_archive(
    source: &[u8],
    context: FormulaContext,
    options: DecodeOptions,
) -> Result<DecodeReport, DecodeError> {
    validate_context(context)?;
    let mut budget = Budget::new(source, options)?;
    decode_formula(
        source,
        context,
        None,
        &mut budget,
        &mut (),
        false,
        DecodeMode::Evaluator,
    )?;
    Ok(budget.report())
}

/// Strict dependency-only inspection for global AST-to-edge proof.
///
/// Canonical evaluator-unsupported local nodes are tagged rather than refused;
/// malformed, noncanonical, and external-owner forms remain hard failures.
pub fn inspect_formula_dependencies_with_visitor<V: FormulaDependencyVisitor>(
    source: &[u8],
    context: FormulaContext,
    options: DecodeOptions,
    visitor: &mut V,
) -> Result<DecodeReport, DecodeError> {
    validate_context(context)?;
    let mut budget = Budget::new(source, options)?;
    decode_formula(
        source,
        context,
        None,
        &mut budget,
        &mut (),
        false,
        DecodeMode::Dependencies,
    )?;
    budget.preflight_callback_pass()?;
    let mut adapter = DependencyAdapter(visitor);
    decode_formula(
        source,
        context,
        None,
        &mut budget,
        &mut adapter,
        true,
        DecodeMode::Dependencies,
    )?;
    Ok(budget.report())
}

struct DependencyAdapter<'visitor, V: ?Sized>(&'visitor mut V);

impl<V: FormulaDependencyVisitor + ?Sized> FormulaVisitor for DependencyAdapter<'_, V> {
    fn visit_node(&mut self, node: FormulaNode) -> Result<(), DecodeError> {
        self.0.visit_node(node)
    }
    fn visit_precedent(&mut self, precedent: LocalPrecedent) -> Result<(), DecodeError> {
        self.0.visit_precedent(precedent)
    }
    fn visit_range(&mut self, range: FormulaWriteRange) -> Result<(), DecodeError> {
        self.0.visit_range(range)
    }
    fn visit_text(&mut self, value: &str) -> Result<(), DecodeError> {
        self.0.visit_text(value)
    }
    fn visit_unsupported_local(&mut self, node: UnsupportedLocal) -> Result<(), DecodeError> {
        self.0.visit_unsupported_local(node)
    }
}

/// Strictly preflight then stream one table-local FormulaArchive.
pub fn decode_formula_archive_with_visitor<V: FormulaVisitor>(
    source: &[u8],
    context: FormulaContext,
    options: DecodeOptions,
    visitor: &mut V,
) -> Result<DecodeReport, DecodeError> {
    validate_context(context)?;
    let mut budget = Budget::new(source, options)?;
    decode_formula(
        source,
        context,
        None,
        &mut budget,
        &mut (),
        false,
        DecodeMode::Evaluator,
    )?;
    budget.preflight_callback_pass()?;
    decode_formula(
        source,
        context,
        None,
        &mut budget,
        visitor,
        true,
        DecodeMode::Evaluator,
    )?;
    Ok(budget.report())
}

/// Strictly preflight and stream the legacy-compatible FormulaArchive AST.
///
/// Unlike [`decode_formula_archive_with_visitor`], this route intentionally
/// models the complete text-rendering surface of the native AST, including
/// dates, arrays, unknown functions, category references, and recursive
/// thunks. The preflight pass fully validates wire framing, UTF-8, required
/// nested messages, and resource ceilings before the first caller callback.
pub fn decode_formula_archive_for_render<V: FormulaRenderVisitor + ?Sized>(
    source: &[u8],
    context: FormulaContext,
    options: DecodeOptions,
    visitor: &mut V,
) -> Result<DecodeReport, DecodeError> {
    validate_context(context)?;
    let render_options = options.for_render();
    let mut budget = Budget::new(source, render_options)?;
    decode_render_archive(source, context, &mut budget, &mut (), false)?;
    budget.preflight_callback_pass()?;
    decode_render_archive(source, context, &mut budget, visitor, true)?;
    Ok(budget.report())
}

/// Strictly inspect dependencies in a writer-canonical archive whose table
/// owner identities were resolved by the Numbers package graph.
pub fn inspect_resolved_formula_dependencies_with_visitor<V: FormulaDependencyVisitor + ?Sized>(
    source: &[u8],
    context: FormulaWriteContext,
    registry: &ResolvedFormulaReadRegistry,
    options: DecodeOptions,
    visitor: &mut V,
) -> Result<DecodeReport, DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let resolution = validate_read_resolution(context, registry, &mut budget)?;
    let local = resolution.local_context();
    decode_formula(
        source,
        local,
        Some(&resolution),
        &mut budget,
        &mut (),
        false,
        DecodeMode::Dependencies,
    )?;
    budget.preflight_callback_pass()?;
    let mut adapter = DependencyAdapter(visitor);
    decode_formula(
        source,
        local,
        Some(&resolution),
        &mut budget,
        &mut adapter,
        true,
        DecodeMode::Dependencies,
    )?;
    Ok(budget.report())
}

/// Strictly preflight and stream a writer-canonical owner-resolved archive.
pub fn decode_resolved_formula_archive_with_visitor<V: FormulaVisitor + ?Sized>(
    source: &[u8],
    context: FormulaWriteContext,
    registry: &ResolvedFormulaReadRegistry,
    options: DecodeOptions,
    visitor: &mut V,
) -> Result<DecodeReport, DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let resolution = validate_read_resolution(context, registry, &mut budget)?;
    let local = resolution.local_context();
    decode_formula(
        source,
        local,
        Some(&resolution),
        &mut budget,
        &mut (),
        false,
        DecodeMode::Evaluator,
    )?;
    budget.preflight_callback_pass()?;
    decode_formula(
        source,
        local,
        Some(&resolution),
        &mut budget,
        visitor,
        true,
        DecodeMode::Evaluator,
    )?;
    Ok(budget.report())
}

pub(super) fn validate_context(context: FormulaContext) -> Result<(), DecodeError> {
    if context.owner == 0
        || context.rows == 0
        || context.columns == 0
        || context.host_row >= context.rows
        || context.host_column >= context.columns
    {
        return Err(DecodeError::invalid(InvalidReason::InvalidCoordinate));
    }
    Ok(())
}
