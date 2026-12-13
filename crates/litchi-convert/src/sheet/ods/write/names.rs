//! Defined names retain their workbook or sheet scope and reference base.

use crate::shared::odf::xml::escaped;
use crate::sheet::{
    model::*,
    ods::formula::{formula, sheet_name, valid_name},
};
use crate::{Category, Location, Reason, Result, report::Recorder};
use litchi_sheet::formula::{BinaryOp, Expr};
use std::fmt::Write as _;

fn address(expr: &Expr, base: &str) -> Option<String> {
    let Expr::Reference(reference) = expr else {
        return None;
    };
    if !matches!(
        reference.target,
        litchi_sheet::formula::Target::Cell(_) | litchi_sheet::formula::Target::Area(..)
    ) {
        return None;
    }
    let printed = formula(expr).ok()?;
    let address = printed.strip_prefix("of:=[")?.strip_suffix(']')?;
    if address == "#REF!" {
        return None;
    }
    Some(if address.starts_with('.') {
        format!("{base}{address}")
    } else {
        address.to_owned()
    })
}

pub(super) fn print_ranges(book: &Workbook, index: usize) -> Option<String> {
    let def = book.names.iter().find(|n| {
        n.scope == NameScope::Sheet(index) && n.builtin == Some(BuiltinName::PrintArea)
    })?;
    fn ranges(expr: &Expr, base: &str) -> Option<String> {
        match expr {
            Expr::Binary(BinaryOp::Union, a, b) => {
                Some(format!("{} {}", ranges(a, base)?, ranges(b, base)?))
            },
            Expr::Paren(expr) => ranges(expr, base),
            expr => address(expr, base),
        }
    }
    ranges(def.formula.as_ref()?, &sheet_name(&book.sheets[index].name))
}

pub(super) fn write_names(
    out: &mut String,
    book: &Workbook,
    scope: NameScope,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let mut opened = false;
    for (index, name) in book
        .names
        .iter()
        .enumerate()
        .filter(|(_, n)| n.scope == scope)
    {
        let location = Location::DefinedName { index };
        let base = match scope {
            NameScope::Sheet(s) => book.sheets.get(s),
            NameScope::Workbook => book.sheets.first(),
        };
        let Some((expr, base)) = name.formula.as_ref().zip(base) else {
            rec.dropped(
                Category::DefinedNames,
                location,
                Reason::FormulaNotTranslatable,
            )?;
            continue;
        };
        let base = sheet_name(&base.name);
        if !valid_name(&name.name) {
            rec.dropped(
                Category::DefinedNames,
                location,
                Reason::FormulaNotTranslatable,
            )?;
            continue;
        }
        if name.function {
            rec.dropped(
                Category::DefinedNames,
                location,
                Reason::FunctionNotAvailable,
            )?;
            continue;
        }
        // A named range needs a sheet qualifier; an expression can keep a
        // reference relative to the sheet on which the name is used.
        let local_reference = super::super::extended_export(rec)
            && matches!(expr, Expr::Reference(r) if r.scope == litchi_sheet::formula::SheetScope::Local);
        let (tag, attr, value) =
            if let Some(addr) = address(expr, &base).filter(|_| !local_reference) {
                ("named-range", "cell-range-address", addr)
            } else {
                match formula(expr) {
                    Ok(expr) => ("named-expression", "expression", expr),
                    Err(reason) => {
                        rec.dropped(Category::DefinedNames, location, reason)?;
                        continue;
                    },
                }
            };
        if !opened {
            out.push_str("<table:named-expressions>");
            opened = true;
        }
        let _ = write!(
            out,
            r#"<table:{tag} table:name="{}" table:base-cell-address="{}.$A$1" table:{attr}="{}"/>"#,
            escaped(&name.name),
            escaped(&base),
            escaped(&value)
        );
        if name.hidden || name.comment.is_some() {
            rec.degraded(Category::DefinedNames, location, Reason::NotYetSupported)?;
        }
        if name.builtin == Some(BuiltinName::PrintTitles)
            || (name.builtin == Some(BuiltinName::PrintArea)
                && !matches!(scope, NameScope::Sheet(s) if print_ranges(book,s).is_some()))
        {
            rec.dropped(Category::PrintSettings, location, Reason::NotYetSupported)?;
        }
        rec.converted(Category::DefinedNames, 1);
    }
    if opened {
        out.push_str("</table:named-expressions>");
    }
    Ok(())
}
