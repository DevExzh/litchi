//! Defined-name spelling rules of the OOXML formats.

use std::collections::HashMap;

use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};
use crate::sheet::formula::{Expr, Function, SheetScope, text};
use crate::sheet::model::Workbook;

/// Whether `name` is a valid SpreadsheetML defined name: a letter,
/// underscore or backslash, then letters, digits, `_`, `.`, `\` or `?`,
/// and no reading as a cell reference, an R1C1 reference or a boolean.
pub(crate) fn is_valid(name: &str) -> bool {
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return false;
    };
    if !(first.is_alphabetic() || first == '_' || first == '\\') {
        return false;
    }
    if !chars.all(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?')) {
        return false;
    }
    let upper = name.to_ascii_uppercase();
    if matches!(upper.as_str(), "TRUE" | "FALSE" | "R" | "C") {
        return false;
    }
    if text::parse_range(name).is_some() {
        return false;
    }
    let r1c1 = upper
        .strip_prefix('R')
        .is_some_and(|rest| rest.chars().all(|c| c.is_ascii_digit() || c == 'C'))
        || upper
            .strip_prefix('C')
            .is_some_and(|rest| rest.chars().all(|c| c.is_ascii_digit()));
    !r1c1
}

/// Renames user names an OOXML target cannot hold, rewriting every
/// formula that refers to them, and reports each rename.
pub(crate) fn sanitize(workbook: &mut Workbook, recorder: &mut Recorder<'_>) -> Result<()> {
    let mut renames: HashMap<String, String> = HashMap::new();
    let taken: Vec<String> = workbook
        .names
        .iter()
        .map(|name| name.name.to_ascii_uppercase())
        .collect();
    for (index, name) in workbook.names.iter_mut().enumerate() {
        if name.builtin.is_some() || is_valid(&name.name) {
            continue;
        }
        let mut candidate: String = std::iter::once('_')
            .chain(name.name.chars().map(|c| {
                if c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?') {
                    c
                } else {
                    '_'
                }
            }))
            .collect();
        while taken.contains(&candidate.to_ascii_uppercase())
            || renames
                .values()
                .any(|held| held.eq_ignore_ascii_case(&candidate))
        {
            candidate.push('_');
        }
        recorder.degraded(
            Category::DefinedNames,
            Location::DefinedName { index },
            Reason::Approximated,
        )?;
        renames.insert(name.name.to_ascii_uppercase(), candidate.clone());
        name.name = candidate;
    }
    if renames.is_empty() {
        return Ok(());
    }
    let rewrite = |expr: &mut Expr| {
        expr.walk_mut(&mut |node| {
            let target = match node {
                Expr::Name(name) | Expr::Call(Function::Custom(name), _) => name,
                _ => return,
            };
            if matches!(target.scope, SheetScope::External { .. }) {
                return;
            }
            if let Some(new) = renames.get(&target.name.to_ascii_uppercase()) {
                target.name.clone_from(new);
            }
        });
    };
    for name in &mut workbook.names {
        if let Some(formula) = &mut name.formula {
            rewrite(formula);
        }
    }
    for sheet in &mut workbook.sheets {
        for cell in &mut sheet.cells {
            if let Some(formula) = &mut cell.formula {
                rewrite(&mut formula.expr);
            }
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn names_follow_the_grammar() {
        for valid in ["Total", "_x", "Sales.2024", "\\path", "Tax_Rate"] {
            assert!(is_valid(valid), "{valid}");
        }
        for invalid in ["A1", "TAX2024", "R1C1", "R", "1abc", "my name", "TRUE", ""] {
            assert!(!is_valid(invalid), "{invalid}");
        }
    }
}
