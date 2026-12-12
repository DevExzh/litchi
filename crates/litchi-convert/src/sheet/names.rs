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
