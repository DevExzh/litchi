//! Publish an indexed declaration and its live alias together.
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};
use crate::sheet::model::{DefinedName, NameScope, Workbook};
use litchi_sheet::formula::{Expr, NameRef, SheetScope};
use litchi_sheet::names::{NameBinding, NameTable, ProjectedName};

pub(super) fn publish(
    workbook: &mut Workbook,
    binding: &NameBinding,
    projected: &ProjectedName,
    mut definition: DefinedName,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    // Excel saves a binary name containing a sheetless cell or area as
    // #N/A. Guessing a sheet would silently bind the name to other data.
    if definition
        .formula
        .as_ref()
        .is_some_and(litchi_xlsx::formula::has_unqualified_reference)
    {
        definition.formula = Some(Expr::Error(litchi_sheet::formula::ErrorValue::NA));
        recorder.degraded(
            Category::DefinedNames,
            Location::DefinedName {
                index: binding.ordinal,
            },
            Reason::FormulaNotTranslatable,
        )?;
    }
    definition.name.clone_from(&projected.declaration);
    if binding.builtin.is_none() && binding.spelling != definition.name {
        recorder.degraded(
            Category::DefinedNames,
            Location::DefinedName {
                index: binding.ordinal,
            },
            Reason::Approximated,
        )?;
    }
    if binding.scope == NameScope::Workbook
        && let Some(alias) = projected.filter_alias()
    {
        workbook.names.push(filter_alias(alias, &definition));
    }
    if let (Some(sheet), Some(alias)) = (projected.alias_sheet, projected.alias_name()) {
        workbook.names.push(DefinedName {
            name: alias.into(),
            builtin: None,
            scope: NameScope::Sheet(sheet),
            hidden: true,
            function: false,
            comment: None,
            formula: Some(Expr::Name(NameRef {
                scope: SheetScope::Local,
                name: definition.binding(binding.ordinal).formula_spelling(),
            })),
        });
    }
    workbook.names.push(definition);
    recorder.published_name(binding.ordinal, workbook.names.len());
    Ok(())
}

pub(super) fn filter_alias(alias: &str, filter: &DefinedName) -> DefinedName {
    DefinedName {
        name: alias.into(),
        builtin: None,
        scope: filter.scope,
        hidden: true,
        comment: None,
        function: false,
        formula: filter.formula.clone(),
    }
}

pub(super) enum Target<'a> {
    Excel(&'a [Option<litchi_xls::writer::book::ExternalLink>]),
    OpenFormula,
}

impl Target<'_> {
    fn unavailable(&self, node: &Expr, owner: NameScope, binding: Option<&NameBinding>) -> bool {
        match self {
            Self::Excel(links) => missing_external(node, links),
            Self::OpenFormula => {
                // Excel evaluates a global definition from the first tab.
                // OpenFormula resolves its unqualified names globally. A
                // sheet-qualified operand already pins the intended scope.
                if owner == NameScope::Workbook
                    && binding.is_some_and(|b| b.scope != NameScope::Workbook)
                    && matches!(
                        node,
                        Expr::Name(NameRef {
                            scope: SheetScope::Local,
                            ..
                        }) | Expr::Call(litchi_sheet::formula::Function::Named(_), _)
                    )
                {
                    return true;
                }
                // The ODS writer publishes a bare name for a print area,
                // but the Excel operand selects a reserved built-in. A bare
                // spelling can itself select a different user declaration.
                matches!(node,Expr::Name(name) if name.name.split_once('.').is_some_and(|(prefix,_)|prefix.eq_ignore_ascii_case("_xlnm")))
                    || binding.is_some_and(|b| b.builtin.is_some())
            },
        }
    }
}

/// Follow name references before removing unavailable definitions. All
/// consumers see the original scope table even when a local shadows a
/// surviving workbook name.
pub(super) fn check_consumers(
    workbook: &mut Workbook,
    bindings: &NameTable,
    target: Target<'_>,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    use crate::sheet::model::CfRule;
    let sheets: Vec<_> = workbook.sheets.iter().map(|s| s.name.clone()).collect();
    let sheet_index = |sheet: &str| sheets.iter().position(|s| s.eq_ignore_ascii_case(sheet));
    let mut dependencies = vec![Vec::new(); workbook.names.len()];
    let mut missing = Vec::new();
    for (i, name) in workbook.names.iter().enumerate() {
        if bindings.entries()[i].kind.is_procedure() {
            missing.push(i);
            continue;
        }
        let Some(formula) = &name.formula else {
            missing.push(i);
            continue;
        };
        let scope = NameScope::Sheet(name.scope.formula_sheet());
        formula.walk(&mut |node| {
            let binding = bindings.node_binding(node, scope, sheet_index);
            if let Some(binding) = binding {
                dependencies[i].push(binding.ordinal);
            }
            if target.unavailable(node, name.scope, binding) {
                missing.push(i);
            }
        });
    }
    let unavailable = litchi_sheet::names::unavailable_names(&dependencies, missing);
    for (i, name) in workbook.names.iter().enumerate() {
        if unavailable.contains(&i) && name.formula.is_some() {
            recorder.dropped(
                Category::DefinedNames,
                Location::DefinedName {
                    index: recorder.name_ordinal(i),
                },
                Reason::FormulaNotTranslatable,
            )?;
        }
    }
    recorder.filter_names(&unavailable);
    let mut ordinal = 0;
    workbook.names.retain(|_| {
        let keep = !unavailable.contains(&ordinal);
        ordinal += 1;
        keep
    });
    for (sheet, grid) in workbook.sheets.iter_mut().enumerate() {
        let affected = |expr: &Expr| {
            let mut lost = false;
            expr.walk(&mut |node| {
                let scope = NameScope::Sheet(sheet);
                let binding = if unavailable.is_empty() && matches!(target, Target::Excel(_)) {
                    None
                } else {
                    bindings.node_binding(node, scope, sheet_index)
                };
                lost |= target.unavailable(node, scope, binding)
                    || binding.is_some_and(|b| unavailable.contains(&b.ordinal));
            });
            lost
        };
        for cell in &mut grid.cells {
            if cell
                .formula
                .as_ref()
                .is_some_and(|formula| affected(&formula.expr))
            {
                lost_formula(
                    recorder,
                    Location::Cell {
                        sheet,
                        row: cell.row,
                        column: cell.column,
                    },
                    &cell.value,
                )?;
                cell.formula = None;
            }
        }
        let mut validations = Vec::new();
        let mut retained = Vec::new();
        for (index, v) in grid.validations.drain(..).enumerate() {
            if v.formula1.iter().chain(&v.formula2).any(affected) {
                recorder.dropped(
                    Category::DataValidation,
                    Location::SheetObject { sheet, index },
                    Reason::FormulaNotTranslatable,
                )?;
            } else {
                retained.push(index);
                validations.push(v);
            }
        }
        recorder.project_rules(sheet, Category::DataValidation, retained);
        grid.validations = validations;
        let mut formats = Vec::new();
        let mut retained = Vec::new();
        for (index, v) in grid.conditional_formats.drain(..).enumerate() {
            let lost = match &v.rule {
                CfRule::Expression(expr) => affected(expr),
                CfRule::CellIs { formulas, .. } => formulas.iter().any(affected),
                CfRule::Top { .. } => false,
            };
            if lost {
                recorder.dropped(
                    Category::ConditionalFormatting,
                    Location::SheetObject { sheet, index },
                    Reason::FormulaNotTranslatable,
                )?;
            } else {
                retained.push(index);
                formats.push(v);
            }
        }
        recorder.project_rules(sheet, Category::ConditionalFormatting, retained);
        grid.conditional_formats = formats;
    }
    Ok(())
}

fn missing_external(node: &Expr, links: &[Option<litchi_xls::writer::book::ExternalLink>]) -> bool {
    use litchi_sheet::formula::Function;
    let (scope, name) = match node {
        Expr::Name(name) | Expr::Call(Function::Custom(name), _) => {
            (&name.scope, Some(name.name.as_str()))
        },
        Expr::Reference(reference) => (&reference.scope, None),
        _ => return false,
    };
    let SheetScope::External { book, first, last } = scope else {
        return false;
    };
    !(*book as usize)
        .checked_sub(1)
        .and_then(|index| links.get(index))
        .and_then(Option::as_ref)
        .is_some_and(|link| link.supports(first.as_deref(), last.as_deref(), name))
}

/// Count a saved value only when the source actually supplied one.
pub(super) fn lost_formula(
    recorder: &mut Recorder<'_>,
    location: Location,
    cache: &crate::sheet::model::Value,
) -> Result<()> {
    if matches!(cache, crate::sheet::model::Value::Blank) {
        recorder.dropped(Category::Formulas, location, Reason::FormulaNotTranslatable)
    } else {
        recorder.degraded(Category::Formulas, location, Reason::CachedValueOnly)
    }
}
