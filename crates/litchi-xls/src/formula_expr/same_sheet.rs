//! Formula text that refers to nothing outside its own worksheet, as cells
//! and worksheet rules of an edited workbook take it.

use super::{EncodeContext, EncodeError, FormulaLimit, Kind, NameToken, encode_any_length, rule};
use crate::error::{Error, Result};
use litchi_sheet::formula::{
    BinaryOp, Expr, Function, NameRef, Reference, SheetScope, Target, functions, functions::Class,
    text,
};

/// Text alone adds no sheet, name or add-in function to the workbook.
pub(super) struct SameSheet;

impl EncodeContext for SameSheet {
    fn ixti(&mut self, _scope: &SheetScope) -> Option<u16> {
        None
    }

    fn name(&mut self, _name: &NameRef) -> Option<NameToken> {
        None
    }

    fn function(&mut self, _function: &Function) -> Option<NameToken> {
        None
    }
}

/// The tokens of a cell formula. `origin` is the anchor of a shared formula,
/// which stores its relative references as offsets from each cell.
pub(crate) fn compile_cell(formula: &str, origin: Option<(u32, u32)>) -> Result<Vec<u8>> {
    let expr = parse(formula)?;
    standalone(&expr, origin)
}

pub(crate) fn standalone(expr: &Expr, origin: Option<(u32, u32)>) -> Result<Vec<u8>> {
    plain(encode_any_length(expr, Kind::Cell(origin), &mut SameSheet))
}

/// A cell with workbook operands, subject to Excel's BIFF8 limits.
pub(crate) fn compile_linked(mut expr: Expr, links: &mut dyn EncodeContext) -> Result<Vec<u8>> {
    super::extension::validate(&mut expr)?;
    plain(super::encode(&expr, super::Root::Cell, links))
}

/// The tokens of a conditional-format or validation formula.
pub(crate) fn compile_rule(formula: &str, kind: Kind) -> Result<Vec<u8>> {
    let expr = parse(formula)?;
    plain(rule::encode(&expr, kind, &mut SameSheet))
}

fn plain(encoded: std::result::Result<super::Encoded, EncodeError>) -> Result<Vec<u8>> {
    let encoded = encoded.map_err(|error| match error {
        EncodeError::Limit {
            limit: FormulaLimit::StringLength,
            value,
            maximum,
        } => Error::StringTooLong {
            field: "formula string literal",
            utf16_units: usize::try_from(value).unwrap_or(usize::MAX),
            limit: usize::try_from(maximum).unwrap_or(usize::MAX),
        },
        error => Error::InvalidFormula(error.to_string()),
    })?;
    if encoded.extra.is_empty() {
        Ok(encoded.rgce)
    } else {
        Err(Error::InvalidFormula(
            "array constants are not supported here".into(),
        ))
    }
}

pub(crate) fn parse(formula: &str) -> Result<Expr> {
    let mut expr =
        text::parse(formula).map_err(|error| Error::InvalidFormula(error.to_string()))?;
    expr.walk_mut(&mut as_excel_reads);
    let mut refused = None;
    expr.walk(&mut |node| match node {
        Expr::Call(Function::Named(name), _)
            if functions::biff8_by_name(name).is_some_and(functions::Biff8Function::macro_only) =>
        {
            refused = Some("only macro sheets can call this function");
        },
        Expr::Binary(BinaryOp::Range | BinaryOp::Union | BinaryOp::Intersect, left, right)
            if !(is_reference(left) && is_reference(right)) =>
        {
            refused = Some("a reference operator joins references");
        },
        _ => {},
    });
    match refused {
        Some(reason) => Err(Error::InvalidFormula(reason.into())),
        None => Ok(expr),
    }
}

/// Whether the formula, once calculated, can be a reference to cells.
pub(crate) fn gives_reference(formula: &str) -> bool {
    text::parse(formula).is_ok_and(|expr| is_reference(&expr))
}

/// Excel negates before it takes the percentage, and two cells joined by a
/// colon are one area however they are spaced.
fn as_excel_reads(node: &mut Expr) {
    if let Expr::Binary(BinaryOp::Range, first, last) = node
        && let (Expr::Reference(first), Expr::Reference(last)) = (&**first, &**last)
        && let (Target::Cell(from), Target::Cell(to)) = (&first.target, &last.target)
        && last.scope == SheetScope::Local
    {
        let target = Target::Area(*from, *to);
        *node = Expr::Reference(Reference {
            scope: first.scope.clone(),
            target,
        });
        return;
    }
    let mut node = node;
    while let Expr::Unary(sign, operand) = node
        && let Expr::Percent(inner) = &mut **operand
    {
        let signed = Expr::Unary(*sign, std::mem::replace(inner, Box::new(Expr::Missing)));
        *node = Expr::Percent(Box::new(signed));
        let Expr::Percent(signed) = node else { return };
        node = signed;
    }
}

/// Whether the operand can be a reference when Excel evaluates it.
fn is_reference(expr: &Expr) -> bool {
    match expr {
        Expr::Reference(_) | Expr::Name(_) => true,
        Expr::Paren(inner) => is_reference(inner),
        Expr::Binary(operator, ..) => matches!(
            operator,
            BinaryOp::Range | BinaryOp::Union | BinaryOp::Intersect
        ),
        Expr::Call(Function::Named(name), _) => {
            functions::biff8_by_name(name).is_some_and(|f| f.returns == Class::Reference)
        },
        _ => false,
    }
}
