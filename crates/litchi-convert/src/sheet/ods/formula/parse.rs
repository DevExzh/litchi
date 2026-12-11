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
    parse_at(source, None)
}

pub(in crate::sheet::ods) fn parse_at(source: &str, base_sheet: Option<&str>) -> Translated<Expr> {
    let source = source.strip_prefix("oooc:").unwrap_or(source);
    let expr = od::Expression::parse(source, &od::Limits::default())
        .map_err(|_| Reason::FormulaNotTranslatable)?;
    node(expr.root(), base_sheet)
}

fn node(n: od::Node<'_>, base_sheet: Option<&str>) -> Translated<Expr> {
    use od::{InfixOperator as Op, Kind};
    let arg = |i| {
        n.child(i)
            .ok_or(Reason::FormulaNotTranslatable)
            .and_then(|n| node(n, base_sheet))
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
            let mut args = n
                .children()
                .map(|n| node(n, base_sheet))
                .collect::<Translated<Vec<_>>>()?;
            if matches!(upper.as_str(), "CEILING" | "FLOOR") {
                return rounding(&upper, args);
            }
            let name = function(&upper, &mut args)?;
            for arg in &mut args {
                // A bare union in an argument list reads as further arguments.
                if matches!(arg, Expr::Binary(BinaryOp::Union, ..)) {
                    *arg = Expr::Paren(Box::new(std::mem::replace(arg, Expr::Missing)));
                }
            }
            Expr::Call(Function::Named(name), args)
        },
        Kind::Reference(reference) => Expr::Reference(reference_expr(reference, base_sheet)?),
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
                            Ok(match node(n, base_sheet)? {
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

pub(in crate::sheet::ods) fn constant_number(e: &Expr) -> Option<f64> {
    use litchi_sheet::formula::{BinaryOp, UnaryOp};
    let value = match e {
        Expr::Number(n) => *n,
        Expr::Paren(v) | Expr::Unary(UnaryOp::Plus, v) => constant_number(v)?,
        Expr::Unary(UnaryOp::Minus, v) => -constant_number(v)?,
        Expr::Percent(v) => constant_number(v)? / 100.,
        Expr::Binary(op, a, b) => {
            let (a, b) = (constant_number(a)?, constant_number(b)?);
            match op {
                BinaryOp::Add => a + b,
                BinaryOp::Sub => a - b,
                BinaryOp::Mul => a * b,
                BinaryOp::Div if b != 0. => a / b,
                BinaryOp::Power => a.powf(b),
                _ => return None,
            }
        },
        _ => return None,
    };
    value.is_finite().then_some(value)
}

/// OpenFormula rejects opposite signs. Excel's .MATH functions accept them.
fn rounding(name: &str, args: Vec<Expr>) -> Translated<Expr> {
    if !(1..=3).contains(&args.len()) {
        return Err(Reason::FormulaNotTranslatable);
    }
    let call = Function::Named(format!("_xlfn.{name}.MATH"));
    let Some(significance) = args.get(1).filter(|s| !matches!(s, Expr::Missing)) else {
        return Ok(Expr::Call(call, args));
    };
    let sign = |arg: &Expr| -> Translated<Expr> {
        if let Some(n) = constant_number(arg) {
            Ok(Expr::Number(if n == 0. { 0. } else { n.signum() }))
        } else if matches!(
            arg,
            Expr::Reference(Reference {
                target: Target::Cell(_),
                ..
            })
        ) {
            Ok(Expr::Call(
                Function::Named("SIGN".into()),
                vec![arg.clone()],
            ))
        } else {
            // Duplicating a volatile operand in the guard could change its value.
            Err(Reason::FormulaNotTranslatable)
        }
    };
    let a = sign(&args[0])?;
    let b = sign(significance)?;
    let error = Expr::Error(ErrorValue::Num);
    if let (Expr::Number(a), Expr::Number(b)) = (&a, &b) {
        return Ok(if a * b < 0. {
            error
        } else {
            Expr::Call(call, args)
        });
    }
    let product = Expr::Binary(BinaryOp::Mul, Box::new(a), Box::new(b));
    // The guard adds zero for matching signs and raises #NUM! for opposite
    // signs. BIFF8 can encode both arithmetic operands without IF jump tokens.
    let min = Expr::Call(
        Function::Named("MIN".into()),
        vec![Expr::Number(0.), product],
    );
    let guard = Expr::Call(Function::Named("SQRT".into()), vec![min]);
    Ok(Expr::Binary(
        BinaryOp::Add,
        Box::new(Expr::Call(call, args)),
        Box::new(guard),
    ))
}

/// Functions Excel 2007 added to its function table whose OpenFormula
/// definition takes the same arguments with the same meaning.
const EXCEL_2007: &[&str] = &[
    "AVERAGEIF",
    "AVERAGEIFS",
    "COUNTIFS",
    "EDATE",
    "EOMONTH",
    "GCD",
    "IFERROR",
    "ISEVEN",
    "ISODD",
    "LCM",
    "MROUND",
    "NETWORKDAYS",
    "QUOTIENT",
    "RANDBETWEEN",
    "SUMIFS",
    "WORKDAY",
    "YEARFRAC",
];

/// The Excel name of the OpenFormula function `upper` called with `args`,
/// completing arguments OpenFormula leaves optional and Excel requires.
/// Calls Excel would reject or read differently are refused.
fn function(upper: &str, args: &mut Vec<Expr>) -> Translated<String> {
    let count = args.len();
    let future = |name: &str, min: usize, max: usize| {
        if (min..=max).contains(&count) {
            Ok(format!("_xlfn.{name}"))
        } else {
            Err(Reason::FormulaNotTranslatable)
        }
    };
    match upper {
        "FORMULA" => return future("FORMULATEXT", 1, 1),
        "SKEWP" => return future("SKEW.P", 1, 255),
        "FDIST" => return future("F.DIST", 4, 4),
        "FINV" => return future("F.INV", 3, 3),
        "DAYS" => return future("DAYS", 2, 2),
        "ROUND" | "ROUNDUP" | "ROUNDDOWN" if count == 1 => args.push(Expr::Number(0.)),
        "INDIRECT"
            if matches!(args.first(), Some(Expr::Text(text))
                if text.contains('.') && address(text).is_ok()) =>
        {
            // Excel reads the OpenFormula sheet separator as part of a name.
            return Err(Reason::ReferenceNotTranslatable);
        },
        _ => {},
    }
    let name = match upper {
        "JIS" => "DBCS",
        s => s
            .strip_prefix("LEGACY.")
            .or_else(|| s.strip_prefix("COM.MICROSOFT."))
            .unwrap_or(s),
    };
    if (name == "COUNTIFS" && !count.is_multiple_of(2))
        || (matches!(name, "SUMIFS" | "AVERAGEIFS") && count.is_multiple_of(2))
    {
        return Err(Reason::FormulaNotTranslatable);
    }
    let arity = litchi_sheet::formula::functions::biff8_by_name(name)
        // BIFF8 stops variable argument lists at 30; Excel 2007 at 255.
        .map(|f| (f.min, if f.max == 30 { 255 } else { f.max }))
        .or_else(|| {
            (EXCEL_2007.contains(&name) || upper.starts_with("COM.MICROSOFT."))
                .then(|| litchi_sheet::formula::functions::biff12_by_name(name))
                .flatten()
                .map(|(_, min, max)| (min, max))
        });
    if let Some((min, max)) = arity {
        return if (usize::from(min)..=usize::from(max)).contains(&args.len()) {
            Ok(name.into())
        } else {
            Err(Reason::FormulaNotTranslatable)
        };
    }
    if !upper.starts_with("COM.MICROSOFT.") {
        return Err(Reason::FunctionNotAvailable);
    }
    let (min, max) = match name {
        "DAYS" => (2, 2),
        "XLOOKUP" => (3, 6),
        "XMATCH" => (2, 4),
        "CEILING.MATH" | "FLOOR.MATH" => (1, 3),
        "CEILING.PRECISE" | "FLOOR.PRECISE" | "ISO.CEILING" => (1, 2),
        "NORM.DIST" | "BINOM.DIST" | "GAMMA.DIST" | "LOGNORM.DIST" | "NEGBINOM.DIST"
        | "WEIBULL.DIST" | "F.DIST" => (4, 4),
        "NORM.INV" | "GAMMA.INV" | "LOGNORM.INV" | "BINOM.INV" | "CONFIDENCE.NORM"
        | "CONFIDENCE.T" | "EXPON.DIST" | "F.DIST.RT" | "F.INV" | "F.INV.RT"
        | "FORECAST.LINEAR" | "POISSON.DIST" | "T.DIST" => (3, 3),
        "NORM.S.DIST" | "CHISQ.DIST.RT" | "CHISQ.INV" | "CHISQ.INV.RT" | "CHISQ.TEST"
        | "COVARIANCE.P" | "COVARIANCE.S" | "F.TEST" | "PERCENTILE.EXC" | "PERCENTILE.INC"
        | "QUARTILE.EXC" | "QUARTILE.INC" | "T.DIST.2T" | "T.DIST.RT" | "T.INV" | "T.INV.2T" => {
            (2, 2)
        },
        "NORM.S.INV" | "GAMMALN.PRECISE" | "ERF.PRECISE" | "ERFC.PRECISE" | "FORMULATEXT" => (1, 1),
        "CHISQ.DIST" => (3, 3),
        "BETA.DIST" => (4, 6),
        "BETA.INV" => (3, 5),
        "HYPGEOM.DIST" => (5, 5),
        "T.TEST" => (4, 4),
        "PERCENTRANK.EXC" | "PERCENTRANK.INC" | "RANK.AVG" | "RANK.EQ" | "Z.TEST" => (2, 3),
        "CONCAT" | "MODE.MULT" | "MODE.SNGL" | "STDEV.P" | "STDEV.S" | "VAR.P" | "VAR.S"
        | "SKEW.P" => (1, 255),
        "TEXTJOIN" | "AGGREGATE" => (3, 255),
        "IFS" if count.is_multiple_of(2) => (2, 254),
        "MINIFS" | "MAXIFS" if count % 2 == 1 => (3, 253),
        "IFS" | "MINIFS" | "MAXIFS" => return Err(Reason::FormulaNotTranslatable),
        "SWITCH" => (3, 254),
        "WORKDAY.INTL" | "NETWORKDAYS.INTL" => (2, 4),
        "FORECAST.ETS" | "FORECAST.ETS.STAT" => (3, 6),
        "FORECAST.ETS.CONFINT" => (3, 7),
        _ => return Err(Reason::FunctionNotAvailable),
    };
    future(name, min, max)
}

pub(in crate::sheet::ods) fn address(text: &str) -> Translated<Reference> {
    address_at(text, None)
}

pub(in crate::sheet::ods) fn address_at(
    text: &str,
    base_sheet: Option<&str>,
) -> Translated<Reference> {
    let reference = addr::Reference::parse(&format!("[{text}]"), &addr::Limits::default())
        .map_err(|_| Reason::ReferenceNotTranslatable)?;
    reference_expr(&reference, base_sheet)
}

fn reference_expr(reference: &addr::Reference, base_sheet: Option<&str>) -> Translated<Reference> {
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
    fn sheet<'a>(e: &'a addr::Endpoint, base_sheet: Option<&str>) -> Translated<Option<&'a str>> {
        match &e.sheet {
            addr::SheetSelector::Explicit(s) if s.subtables.is_empty() => match base_sheet {
                Some(base) if !s.sheet.absolute && s.sheet.name == base => Ok(None),
                Some(_) if !s.sheet.absolute => Err(Reason::ReferenceNotTranslatable),
                _ => Ok(Some(&s.sheet.name)),
            },
            addr::SheetSelector::Explicit(_) => Err(Reason::ReferenceNotTranslatable),
            _ => Ok(None),
        }
    }
    let scope = match (
        sheet(first, base_sheet)?,
        last.map(|e| sheet(e, base_sheet)).transpose()?.flatten(),
    ) {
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
