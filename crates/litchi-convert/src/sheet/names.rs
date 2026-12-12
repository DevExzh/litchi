//! Publish an indexed declaration and its live alias together.
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};
use crate::sheet::model::{DefinedName, NameScope, Workbook};
use litchi_sheet::formula::{Expr, NameRef, SheetScope};
use litchi_sheet::names::{NameBinding, ProjectedName};

pub(super) fn publish(
    workbook: &mut Workbook,
    binding: &NameBinding,
    projected: &ProjectedName,
    mut definition: DefinedName,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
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
