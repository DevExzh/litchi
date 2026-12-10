//! OpenFormula syntax and references are parsed by the ODS reader. Translate the
//! resulting tree directly so quoting, relative coordinates and precedence survive.

use crate::Reason;
use litchi_ods::codec::formula::{expression as od, reference as addr};
use litchi_sheet::formula::{
    BinaryOp, CellRef, Constant, ErrorValue, Expr, Function, NameRef, Reference, SheetScope,
    Target, UnaryOp,
};

type Translated<T> = Result<T, Reason>;

pub(in crate::sheet::ods) fn parse(source: &str) -> Translated<Expr> {
    let source = source.strip_prefix("oooc:").unwrap_or(source);
    let expr = od::Expression::parse(source, &od::Limits::default())
        .map_err(|_| Reason::FormulaNotTranslatable)?;
    node(expr.root())
}

fn node(n: od::Node<'_>) -> Translated<Expr> {
    use od::{InfixOperator as Op, Kind};
    let arg = |i| {
        n.child(i)
            .ok_or(Reason::FormulaNotTranslatable)
            .and_then(node)
            .map(Box::new)
    };
    Ok(match n.kind() {
        Kind::Number => Expr::Number(
            n.text()
                .parse::<f64>()
                .ok()
                .filter(|v| v.is_finite())
                .ok_or(Reason::FormulaNotTranslatable)?,
        ),
        Kind::String => Expr::Text(
            n.text()
                .strip_prefix('"')
                .and_then(|t| t.strip_suffix('"'))
                .ok_or(Reason::FormulaNotTranslatable)?
                .replace("\"\"", "\""),
        ),
        Kind::Prefix(op) => Expr::Unary(
            match op {
                od::PrefixOperator::Minus => UnaryOp::Minus,
                od::PrefixOperator::Plus => UnaryOp::Plus,
            },
            arg(0)?,
        ),
        Kind::Postfix(od::PostfixOperator::Percent) => Expr::Percent(arg(0)?),
        Kind::Parenthesized => Expr::Paren(arg(0)?),
        Kind::Infix(op) => Expr::Binary(
            match op {
                Op::Range => BinaryOp::Range,
                Op::Intersection => BinaryOp::Intersect,
                Op::Union => BinaryOp::Union,
                Op::Power => BinaryOp::Power,
                Op::Multiply => BinaryOp::Mul,
                Op::Divide => BinaryOp::Div,
                Op::Add => BinaryOp::Add,
                Op::Subtract => BinaryOp::Sub,
                Op::Concatenate => BinaryOp::Concat,
                Op::Equal => BinaryOp::Eq,
                Op::NotEqual => BinaryOp::Ne,
                Op::Less => BinaryOp::Lt,
                Op::LessEqual => BinaryOp::Le,
                Op::Greater => BinaryOp::Gt,
                Op::GreaterEqual => BinaryOp::Ge,
            },
            arg(0)?,
            arg(1)?,
        ),
        Kind::Function { name } => {
            let upper = name.to_ascii_uppercase();
            if matches!(upper.as_str(), "TRUE" | "FALSE") && n.child_count() == 0 {
                return Ok(Expr::Bool(upper == "TRUE"));
            }
            let name = match upper.as_str() {
                "FORMULA" => "_xlfn.FORMULATEXT".into(),
                "SKEWP" => "_xlfn.SKEW.P".into(),
                "JIS" => "DBCS".into(),
                "FDIST" => "_xlfn.F.DIST".into(),
                "FINV" => "_xlfn.F.INV".into(),
                s => {
                    let name = s
                        .strip_prefix("LEGACY.")
                        .or_else(|| s.strip_prefix("COM.MICROSOFT."))
                        .unwrap_or(s);
                    if litchi_sheet::formula::functions::biff8_by_name(name).is_some() {
                        name.into()
                    } else if s.starts_with("COM.MICROSOFT.")
                        && super::print::formula(&Expr::Call(Function::Named(name.into()), vec![]))
                            .is_ok()
                    {
                        format!("_xlfn.{name}")
                    } else {
                        return Err(Reason::FunctionNotAvailable);
                    }
                },
            };
            Expr::Call(
                Function::Named(name),
                n.children().map(node).collect::<Translated<_>>()?,
            )
        },
        Kind::Reference(reference) => Expr::Reference(reference_expr(reference)?),
        Kind::NamedExpression { name, scope } => Expr::Name(NameRef {
            scope: match scope {
                od::NameScope::Simple { .. } => SheetScope::Local,
                od::NameScope::SheetLocal { sheet, .. } => {
                    SheetScope::Sheet(sheet.replace("''", "'"))
                },
                _ => return Err(Reason::ReferenceNotTranslatable),
            },
            name: name.to_owned(),
        }),
        Kind::Error => {
            Expr::Error(ErrorValue::from_text(n.text()).ok_or(Reason::FormulaNotTranslatable)?)
        },
        Kind::Missing => Expr::Missing,
        Kind::Array(d) if d.is_rectangular() => Expr::Array(
            n.children()
                .map(|r| {
                    r.children()
                        .map(|n| {
                            Ok(match node(n)? {
                                Expr::Number(v) => Constant::Number(v),
                                Expr::Text(v) => Constant::Text(v),
                                Expr::Bool(v) => Constant::Bool(v),
                                Expr::Error(v) => Constant::Error(v),
                                _ => return Err(Reason::FormulaNotTranslatable),
                            })
                        })
                        .collect::<Translated<_>>()
                })
                .collect::<Translated<_>>()?,
        ),
        _ => return Err(Reason::FormulaNotTranslatable),
    })
}

pub(in crate::sheet::ods) fn address(text: &str) -> Translated<Reference> {
    let reference = addr::Reference::parse(&format!("[{text}]"), &addr::Limits::default())
        .map_err(|_| Reason::ReferenceNotTranslatable)?;
    reference_expr(&reference)
}

fn reference_expr(reference: &addr::Reference) -> Translated<Reference> {
    use addr::Address;
    let a = match reference {
        addr::Reference::Local(a) => a,
        addr::Reference::Error => {
            return Ok(Reference {
                scope: SheetScope::Local,
                target: Target::Error,
            });
        },
        _ => return Err(Reason::ReferenceNotTranslatable),
    };
    let (first, last, target) = match a {
        Address::Cell(a) => (a, None, Target::Cell(coord(a)?)),
        Address::Cells(a, b) => (a, Some(b), Target::Area(coord(a)?, coord(b)?)),
        Address::Rows(a, b) => (a, Some(b), Target::Rows(coord(a)?, coord(b)?)),
        Address::Columns(a, b) => (a, Some(b), Target::Columns(coord(a)?, coord(b)?)),
    };
    fn sheet(e: &addr::Endpoint) -> Translated<Option<&str>> {
        match &e.sheet {
            addr::SheetSelector::Explicit(s) if s.subtables.is_empty() => Ok(Some(&s.sheet.name)),
            addr::SheetSelector::Explicit(_) => Err(Reason::ReferenceNotTranslatable),
            _ => Ok(None),
        }
    }
    let scope = match (sheet(first)?, last.map(sheet).transpose()?.flatten()) {
        (Some(a), Some(b)) if a != b => SheetScope::Span(a.to_owned(), b.to_owned()),
        (Some(a), _) => SheetScope::Sheet(a.to_owned()),
        (None, None) => SheetScope::Local,
        _ => return Err(Reason::ReferenceNotTranslatable),
    };
    Ok(Reference { scope, target })
}

fn coord(e: &addr::Endpoint) -> Translated<CellRef> {
    use addr::EndpointValue::*;
    let (col, row) = match &e.value {
        Cell(c) => (Some(&c.column), Some(&c.row)),
        Column(c) => (Some(c), None),
        Row(r) => (None, Some(r)),
    };
    let mut column = 0u32;
    if let Some(c) = col {
        for b in c.label.bytes() {
            let digit = b
                .to_ascii_uppercase()
                .checked_sub(b'A')
                .filter(|i| *i < 26)
                .ok_or(Reason::ReferenceNotTranslatable)?;
            column = column
                .checked_mul(26)
                .and_then(|n| n.checked_add(u32::from(digit) + 1))
                .ok_or(Reason::ReferenceNotTranslatable)?;
        }
    }
    let value = CellRef::new(
        row.map_or(0, |r| r.number.saturating_sub(1)),
        column.saturating_sub(1),
        row.is_some_and(|r| r.absolute),
        col.is_some_and(|c| c.absolute),
    );
    if value.row > litchi_sheet::formula::MAX_ROW
        || value.column > litchi_sheet::formula::MAX_COLUMN
    {
        return Err(Reason::ReferenceNotTranslatable);
    }
    Ok(value)
}
