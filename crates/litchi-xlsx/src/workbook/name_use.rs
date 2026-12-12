//! Dependency checks for changes to a defined name's identity.

use super::{Workbook, WorksheetKind, cell_search, worksheet};
use crate::conditional_formatting::{Payload, Rule, ValueKind};
use crate::data_validation::ListSource;
use crate::error::{Result, invalid};
use litchi_sheet::formula::text::parse;
use litchi_sheet::names::{NameScope, NameTable};

impl Workbook {
    /// Find the first cell, conditional rule, validation or defined name whose
    /// formula uses this declaration. An unfamiliar formula containing the
    /// spelling is treated conservatively.
    pub fn defined_name_dependency(&self, index: usize) -> Result<Option<String>> {
        let names = self.defined_names();
        let target = names
            .get(index)
            .ok_or_else(|| invalid("defined-name index outside the workbook"))?;
        let mut bindings = NameTable::default();
        for (i, name) in names.iter().enumerate() {
            bindings.push_binding(name.binding(i));
        }
        let uses = |sheet: usize, formula: &str| {
            if !mentions(formula, &target.name) {
                return false;
            }
            let Ok(expr) = parse(formula) else {
                return true;
            };
            let mut found = false;
            expr.walk(&mut |node| {
                let binding = bindings.node_binding(node, NameScope::Sheet(sheet), |s| {
                    self.sheets()
                        .position(|tab| tab.name().to_lowercase() == s.to_lowercase())
                });
                found |= binding.is_some_and(|binding| binding.ordinal == index);
            });
            found
        };
        for (i, sheet) in self.sheets().enumerate() {
            if sheet.kind() != WorksheetKind::Worksheet {
                continue;
            }
            let used = |f: &str| uses(i, f);
            if let Some(address) = cell_search::first_formula(worksheet::xml(&sheet)?, used)? {
                return Ok(Some(format!("/sheet[{}]/{address}", i + 1)));
            }
            for (n, rule) in sheet
                .conditional_formattings()?
                .iter()
                .flat_map(|group| &group.rules)
                .enumerate()
            {
                if rule_formulas(rule).any(used) {
                    return Ok(Some(format!("/sheet[{}]/cf[{}]", i + 1, n + 1)));
                }
            }
            for (n, validation) in sheet
                .data_validations()?
                .iter()
                .flat_map(|group| group.validations())
                .enumerate()
            {
                if matches!(validation.formula1(),Some(ListSource::Formula(f)) if used(f.as_str()))
                    || validation.formula2().is_some_and(|f| used(f.as_str()))
                {
                    return Ok(Some(format!("/sheet[{}]/validation[{}]", i + 1, n + 1)));
                }
            }
        }
        Ok(names
            .iter()
            .enumerate()
            .find(|(i, name)| {
                *i != index
                    && uses(
                        bindings.entries()[*i].scope.formula_sheet(),
                        &name.reference,
                    )
            })
            .map(|(i, _)| format!("/namedrange[{}]", i + 1)))
    }
}

fn rule_formulas(rule: &Rule) -> impl Iterator<Item = &str> {
    let thresholds = match rule.payload.as_ref() {
        Some(Payload::ColorScale(c)) => c.thresholds.as_slice(),
        Some(Payload::DataBar(c)) => &c.thresholds,
        Some(Payload::IconSet(c)) => &c.thresholds,
        Some(Payload::IconSet14(c)) => &c.thresholds,
        None => &[],
    };
    rule.formulas.iter().map(String::as_str).chain(
        thresholds
            .iter()
            .filter(|v| v.kind == ValueKind::Formula)
            .filter_map(|v| v.formula.as_deref().or(v.value.as_deref())),
    )
}

fn mentions(text: &str, name: &str) -> bool {
    if name.is_empty() {
        return false;
    }
    if text.is_ascii() && name.is_ascii() {
        text.as_bytes()
            .windows(name.len())
            .any(|s| s.eq_ignore_ascii_case(name.as_bytes()))
    } else {
        text.to_lowercase().contains(&name.to_lowercase())
    }
}
