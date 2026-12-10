//! Dependency checks for changes to a defined name's identity.

use super::{Workbook, WorksheetKind, cell_search, worksheet};
use crate::error::{Result, invalid};
use crate::raw::DefinedName;
use litchi_sheet::formula::{Expr, Function, NameRef, SheetScope, text::parse};

impl Workbook {
    /// Find a worksheet cell or another defined name whose formula uses this
    /// definition. The returned positional path identifies the first dependency.
    /// An unfamiliar formula containing the name is treated conservatively.
    pub fn defined_name_dependency(&self, index: usize) -> Result<Option<String>> {
        let names = self.defined_names();
        let target = names
            .get(index)
            .ok_or_else(|| invalid("defined-name index outside the workbook"))?;
        for (position, sheet) in self.sheets().enumerate() {
            if sheet.kind() != WorksheetKind::Worksheet {
                continue;
            }
            if let Some(address) = cell_search::first_formula(worksheet::xml(&sheet)?, |formula| {
                uses(self, target, Some(position), formula)
            })? {
                return Ok(Some(format!("/sheet[{}]/{address}", position + 1)));
            }
        }
        Ok(names
            .iter()
            .enumerate()
            .find(|(i, name)| {
                *i != index
                    && uses(
                        self,
                        target,
                        name.local_sheet_id.map(|n| n as usize),
                        &name.reference,
                    )
            })
            .map(|(i, _)| format!("/namedrange[{}]", i + 1)))
    }
}

fn uses(book: &Workbook, target: &DefinedName, context: Option<usize>, text: &str) -> bool {
    if target.name.is_empty() {
        return false;
    }
    let possible = if text.is_ascii() && target.name.is_ascii() {
        text.as_bytes()
            .windows(target.name.len())
            .any(|s| s.eq_ignore_ascii_case(target.name.as_bytes()))
    } else {
        text.to_lowercase().contains(&target.name.to_lowercase())
    };
    if !possible {
        return false;
    }
    let Ok(expression) = parse(text) else {
        return true;
    };
    let resolves = |spelling: &str, scope: &SheetScope| {
        if !same_name(spelling, &target.name) {
            return false;
        }
        let sheet = match scope {
            SheetScope::Local => context,
            SheetScope::Sheet(s) => book.sheets().position(|sheet| same_name(sheet.name(), s)),
            _ => return false,
        };
        if let Some(scope) = target.local_sheet_id {
            return sheet == Some(scope as usize);
        }
        !book.defined_names().iter().any(|n| {
            n.local_sheet_id.is_some()
                && n.local_sheet_id.map(|i| i as usize) == sheet
                && same_name(&n.name, spelling)
        })
    };
    let mut found = false;
    expression.walk(&mut |e| match e {
        Expr::Name(NameRef { name, scope })
        | Expr::Call(Function::Custom(NameRef { name, scope }), _) => {
            found |= resolves(name, scope)
        },
        Expr::Call(Function::Named(name), _) => found |= resolves(name, &SheetScope::Local),
        _ => {},
    });
    found
}

fn same_name(left: &str, right: &str) -> bool {
    left.chars()
        .flat_map(char::to_lowercase)
        .eq(right.chars().flat_map(char::to_lowercase))
}
