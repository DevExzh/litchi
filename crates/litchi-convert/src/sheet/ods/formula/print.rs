//! OpenFormula expressions (ODF 1.3 part 4, chapter 5).

use std::fmt::Write as _;

use litchi_sheet::formula::{
    BinaryOp, CellRef, Constant, ErrorValue, Expr, Function, NameRef, Reference, SheetScope,
    Target, UnaryOp, text,
};

use crate::Reason;

type Printed<T> = Result<T, Reason>;

pub(in crate::sheet::ods) fn formula(expr: &Expr) -> Printed<String> {
    let mut output = String::with_capacity(32);
    output.push_str("of:=");
    let mut pending = Vec::with_capacity(16);
    expression(&mut output, expr, 0, &mut pending)?;
    while let Some(step) = pending.pop() {
        match step {
            Step::Expr(expr, minimum) => expression(&mut output, expr, minimum, &mut pending)?,
            Step::Text(text) => output.push_str(text),
        }
    }
    // Printable ASCII, the usual case, needs no look at each character.
    let printable = output
        .bytes()
        .fold(true, |all, byte| all & (b' '..=b'~').contains(&byte));
    if !printable && !output.chars().all(crate::shared::odf::xml::is_xml_char) {
        return Err(Reason::FormulaNotTranslatable);
    }
    Ok(output)
}

/// What remains to be written, last first: an expression with the lowest
/// precedence it can have without parentheses, or text.
enum Step<'a> {
    Expr(&'a Expr, u8),
    Text(&'static str),
}

/// Write an expression down to the end of its first operand and queue the
/// rest.
#[inline(never)]
fn expression<'a>(
    out: &mut String,
    mut expr: &'a Expr,
    mut minimum: u8,
    pending: &mut Vec<Step<'a>>,
) -> Printed<()> {
    loop {
        let precedence = match expr {
            Expr::Binary(op, ..) => op.precedence(),
            Expr::Unary(..) => 7,
            Expr::Percent(_) => 6,
            _ => 11,
        };
        if precedence < minimum {
            out.push('(');
            pending.push(Step::Text(")"));
        }
        let first: (&Expr, u8) = match expr {
            Expr::Call(Function::Named(name), args) => {
                function(out, name)?;
                out.push('(');
                pending.push(Step::Text(")"));
                let Some((first, rest)) = args.split_first() else {
                    return Ok(());
                };
                for arg in rest.iter().rev() {
                    pending.push(Step::Expr(arg, 0));
                    pending.push(Step::Text(";"));
                }
                (first, 0)
            },
            Expr::Unary(op, arg) => {
                out.push(if *op == UnaryOp::Minus { '-' } else { '+' });
                (arg, precedence)
            },
            Expr::Percent(arg) => {
                pending.push(Step::Text("%"));
                (arg, precedence)
            },
            Expr::Binary(op, left, right) => {
                pending.push(Step::Expr(right, precedence + 1));
                pending.push(Step::Text(match op {
                    BinaryOp::Intersect => "!",
                    BinaryOp::Union => "~",
                    _ => op.text(),
                }));
                (left, precedence)
            },
            Expr::Paren(inner) => {
                out.push('(');
                pending.push(Step::Text(")"));
                (inner, 0)
            },
            operand => return self::operand(out, operand),
        };
        (expr, minimum) = first;
    }
}

/// Write an expression without operands.
fn operand(out: &mut String, expr: &Expr) -> Printed<()> {
    match expr {
        Expr::Number(value) => number(out, *value)?,
        Expr::Text(value) => string(out, value),
        Expr::Bool(value) => boolean(out, *value),
        Expr::Error(value) => error(out, *value)?,
        Expr::Missing => {},
        Expr::Array(rows) => {
            let columns = rows.first().map_or(0, Vec::len);
            if columns == 0 || rows.iter().any(|row| row.len() != columns) {
                return Err(Reason::FormulaNotTranslatable);
            }
            out.push('{');
            for (r, row) in rows.iter().enumerate() {
                if r > 0 {
                    out.push('|');
                }
                for (c, value) in row.iter().enumerate() {
                    if c > 0 {
                        out.push(';');
                    }
                    match value {
                        Constant::Number(n) => number(out, *n)?,
                        Constant::Text(s) => string(out, s),
                        Constant::Bool(b) => boolean(out, *b),
                        Constant::Error(e) => error(out, *e)?,
                        Constant::Empty => return Err(Reason::FormulaNotTranslatable),
                    }
                }
            }
            out.push('}');
        },
        Expr::Reference(reference) => reference_text(out, reference)?,
        Expr::Name(name) => defined_name(out, name)?,
        Expr::Structured(_) => return Err(Reason::ReferenceNotTranslatable),
        _ => return Err(Reason::FunctionNotAvailable),
    }
    Ok(())
}

#[inline(never)]
fn number(out: &mut String, n: f64) -> Printed<()> {
    if !n.is_finite() {
        return Err(Reason::FormulaNotTranslatable);
    }
    out.push_str(&text::number(n));
    Ok(())
}

#[inline(never)]
fn boolean(out: &mut String, value: bool) {
    out.push_str(if value { "TRUE()" } else { "FALSE()" });
}

pub(in crate::sheet::ods) fn error_literal(value: ErrorValue) -> Printed<&'static str> {
    match value {
        ErrorValue::GettingData | ErrorValue::Spill | ErrorValue::Calc => {
            Err(Reason::FormulaNotTranslatable)
        },
        error => Ok(error.text()),
    }
}

#[inline(never)]
fn error(out: &mut String, value: ErrorValue) -> Printed<()> {
    out.push_str(error_literal(value)?);
    Ok(())
}

#[inline(never)]
fn string(out: &mut String, value: &str) {
    out.push('"');
    out.push_str(&value.replace('"', "\"\""));
    out.push('"');
}

/// Explicit Excel sheet qualifiers stay fixed when a formula is filled.
pub(in crate::sheet::ods) fn sheet_name(name: &str) -> String {
    if text::needs_quotes(name) || name.contains('.') {
        format!("$'{}'", name.replace('\'', "''"))
    } else {
        format!("${name}")
    }
}

fn reference_text(out: &mut String, reference: &Reference) -> Printed<()> {
    if reference.scope == SheetScope::Deleted || reference.target == Target::Error {
        out.push_str("[#REF!]");
        return Ok(());
    }
    let (first_sheet, last_sheet) = match &reference.scope {
        SheetScope::Local => (None, None),
        SheetScope::Sheet(name) => (Some(name), None),
        SheetScope::Span(first, last) => (Some(first), Some(last)),
        _ => return Err(Reason::ReferenceNotTranslatable),
    };
    let (first, last) = match reference.target {
        Target::Cell(cell) => (cell, last_sheet.map(|_| cell)),
        Target::Area(a, b) | Target::Rows(a, b) | Target::Columns(a, b) => (a, Some(b)),
        Target::Error => return Err(Reason::ReferenceNotTranslatable),
    };
    out.push('[');
    let endpoint = |out: &mut String, sheet: Option<&String>, cell: CellRef| -> Printed<()> {
        if let Some(sheet) = sheet {
            // A binary reader can retain the external workbook qualifier
            // inside the sheet token. Brackets cannot occur in an Excel tab name.
            if sheet.contains(['[', ']']) {
                return Err(Reason::ReferenceNotTranslatable);
            }
            out.push_str(&sheet_name(sheet));
        }
        out.push('.');
        if !matches!(reference.target, Target::Rows(..)) {
            if cell.column > litchi_sheet::formula::MAX_COLUMN {
                return Err(Reason::ReferenceNotTranslatable);
            }
            if cell.column_absolute {
                out.push('$');
            }
            out.push_str(&text::column_letters(cell.column));
        }
        if !matches!(reference.target, Target::Columns(..)) {
            if cell.row > litchi_sheet::formula::MAX_ROW {
                return Err(Reason::ReferenceNotTranslatable);
            }
            if cell.row_absolute {
                out.push('$');
            }
            let _ = write!(out, "{}", cell.row + 1);
        }
        Ok(())
    };
    endpoint(out, first_sheet, first)?;
    if let Some(last) = last {
        out.push(':');
        endpoint(out, last_sheet, last)?;
    }
    out.push(']');
    Ok(())
}

pub(in crate::sheet::ods) fn valid_name(name: &str) -> bool {
    let mut chars = name.chars();
    if !chars.next().is_some_and(|c| c.is_alphabetic() || c == '_')
        || !chars.all(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
        || text::parse_range(name).is_some()
    {
        return false;
    }
    let upper = name.to_ascii_uppercase();
    let digits = |s: &str| s.bytes().all(|c| c.is_ascii_digit());
    // Bare R and C and their row/column addresses are reserved. A second
    // C in a name like RCC is an identifier character, not an address.
    if let Some(rest) = upper.strip_prefix('R') {
        let (row, column) = rest.split_once('C').unwrap_or((rest, ""));
        if digits(row) && digits(column) {
            return false;
        }
    }
    !upper.strip_prefix('C').is_some_and(digits) && !matches!(upper.as_str(), "TRUE" | "FALSE")
}

fn defined_name(out: &mut String, name: &NameRef) -> Printed<()> {
    if !valid_name(&name.name) {
        return Err(Reason::FormulaNotTranslatable);
    }
    match &name.scope {
        SheetScope::Local => {},
        SheetScope::Sheet(sheet) => {
            if sheet.contains(['[', ']']) {
                return Err(Reason::ReferenceNotTranslatable);
            }
            let _ = write!(out, "$'{}'.", sheet.replace('\'', "''"));
        },
        _ => return Err(Reason::ReferenceNotTranslatable),
    }
    out.push_str(&name.name);
    Ok(())
}

fn function(out: &mut String, name: &str) -> Printed<()> {
    let uppercase;
    let name = if name.bytes().any(|c| c.is_ascii_lowercase()) {
        uppercase = name.to_ascii_uppercase();
        uppercase.as_str()
    } else {
        name
    };
    let name = name.strip_prefix("_XLFN.").unwrap_or(name);
    let name = name.strip_prefix("_XLWS.").unwrap_or(name);
    let mapped = match name {
        "FORMULATEXT" => "FORMULA",
        "SKEW.P" => "SKEWP",
        "DBCS" => "JIS",
        "USDOLLAR" => "DOLLAR",
        "F.DIST" => "FDIST",
        "F.INV" => "FINV",
        "CHIDIST" | "CHIINV" | "CHITEST" | "FDIST" | "FINV" | "NORMSDIST" | "NORMSINV"
        | "TDIST" => {
            out.push_str("LEGACY.");
            name
        },
        "AGGREGATE"
        | "BAHTTEXT"
        | "BETA.DIST"
        | "BETA.INV"
        | "BINOM.DIST"
        | "BINOM.INV"
        | "CEILING"
        | "CEILING.MATH"
        | "CEILING.PRECISE"
        | "CHISQ.DIST"
        | "CHISQ.DIST.RT"
        | "CHISQ.INV"
        | "CHISQ.INV.RT"
        | "CHISQ.TEST"
        | "CONCAT"
        | "CONFIDENCE.NORM"
        | "CONFIDENCE.T"
        | "COVARIANCE.P"
        | "COVARIANCE.S"
        | "ERF.PRECISE"
        | "ERFC.PRECISE"
        | "EXPON.DIST"
        | "F.DIST.RT"
        | "F.INV.RT"
        | "F.TEST"
        | "FLOOR"
        | "FLOOR.MATH"
        | "FLOOR.PRECISE"
        | "FORECAST.ETS"
        | "FORECAST.ETS.CONFINT"
        | "FORECAST.ETS.SEASONALITY"
        | "FORECAST.ETS.STAT"
        | "FORECAST.LINEAR"
        | "GAMMA.DIST"
        | "GAMMA.INV"
        | "GAMMALN.PRECISE"
        | "HYPGEOM.DIST"
        | "IFS"
        | "ISO.CEILING"
        | "LOGNORM.DIST"
        | "LOGNORM.INV"
        | "MAXIFS"
        | "MINIFS"
        | "MODE.MULT"
        | "MODE.SNGL"
        | "NEGBINOM.DIST"
        | "NETWORKDAYS.INTL"
        | "NORM.DIST"
        | "NORM.INV"
        | "NORM.S.DIST"
        | "NORM.S.INV"
        | "PERCENTILE.EXC"
        | "PERCENTILE.INC"
        | "PERCENTRANK.EXC"
        | "PERCENTRANK.INC"
        | "POISSON.DIST"
        | "QUARTILE.EXC"
        | "QUARTILE.INC"
        | "RANK.AVG"
        | "RANK.EQ"
        | "STDEV.P"
        | "STDEV.S"
        | "SWITCH"
        | "T.DIST"
        | "T.DIST.2T"
        | "T.DIST.RT"
        | "T.INV"
        | "T.INV.2T"
        | "T.TEST"
        | "TEXTJOIN"
        | "VAR.P"
        | "VAR.S"
        | "WEIBULL.DIST"
        | "WORKDAY.INTL"
        | "XLOOKUP"
        | "XMATCH"
        | "Z.TEST" => {
            out.push_str("COM.MICROSOFT.");
            name
        },
        name if litchi_ods::codec::formula::is_valid_function(name) => name,
        _ => return Err(Reason::FunctionNotAvailable),
    };
    out.push_str(mapped);
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn openformula_expressions() {
        let cases = [
            ("0", "0"),
            ("1.25", "1.25"),
            ("-42", "-42"),
            ("+1", "+1"),
            ("TRUE", "TRUE()"),
            ("FALSE", "FALSE()"),
            ("\"a\"\"b\"", "\"a\"\"b\""),
            ("#DIV/0!", "#DIV/0!"),
            ("#N/A", "#N/A"),
            ("#NUM!", "#NUM!"),
            ("#NAME?", "#NAME?"),
            ("#VALUE!", "#VALUE!"),
            ("#NULL!", "#NULL!"),
            ("A1", "[.A1]"),
            ("$A$1", "[.$A$1]"),
            ("A$2", "[.A$2]"),
            ("$B3", "[.$B3]"),
            ("Z1:AA2", "[.Z1:.AA2]"),
            ("$A:$C", "[.$A:.$C]"),
            ("2:$4", "[.2:.$4]"),
            ("Data!B2", "[$Data.B2]"),
            ("Data!$A1:B$2", "[$Data.$A1:.B$2]"),
            ("'Q.1'!A1", "[$'Q.1'.A1]"),
            ("'Bob''s sheet'!B2", "[$'Bob''s sheet'.B2]"),
            ("Jan:Mar!B2", "[$Jan.B2:$Mar.B2]"),
            ("Jan:Mar!A1:B2", "[$Jan.A1:$Mar.B2]"),
            ("Jan:Mar!A:C", "[$Jan.A:$Mar.C]"),
            ("XFD1048576", "[.XFD1048576]"),
            ("1+2*3", "1+2*3"),
            ("(1+2)*3", "(1+2)*3"),
            ("2^(3^2)", "2^(3^2)"),
            ("2^3^2", "2^3^2"),
            ("1-(2-3)", "1-(2-3)"),
            ("-(A1+1)", "-([.A1]+1)"),
            ("(A1+2)%", "([.A1]+2)%"),
            ("1/2", "1/2"),
            ("B1&\"!\"", "[.B1]&\"!\""),
            ("A1<=B2", "[.A1]<=[.B2]"),
            ("A1>=2", "[.A1]>=2"),
            ("A1<>0", "[.A1]<>0"),
            ("A1=0", "[.A1]=0"),
            ("A1<0", "[.A1]<0"),
            ("A1>0", "[.A1]>0"),
            ("A1 B2", "[.A1]![.B2]"),
            ("(A1,B2)", "([.A1]~[.B2])"),
            ("{1,2;3,4}", "{1;2|3;4}"),
            ("{\"hi\",TRUE;#N/A,2}", "{\"hi\";TRUE()|#N/A;2}"),
            ("SUM(A1:B2,3)", "SUM([.A1:.B2];3)"),
            ("ROUND(1.234,2)", "ROUND(1.234;2)"),
            ("IF(A1,,B1)", "IF([.A1];;[.B1])"),
            ("NOW()", "NOW()"),
            ("Named_Total", "Named_Total"),
            (
                "_xlfn.NORM.DIST(0,0,1,TRUE)",
                "COM.MICROSOFT.NORM.DIST(0;0;1;TRUE())",
            ),
            (
                "_xlfn.PERCENTILE.INC(A1:A2,0.5)",
                "COM.MICROSOFT.PERCENTILE.INC([.A1:.A2];0.5)",
            ),
            (
                "_xlfn.RANK.EQ(3,A1:A2)",
                "COM.MICROSOFT.RANK.EQ(3;[.A1:.A2])",
            ),
            (
                "_xlfn.MODE.SNGL(A1:A3)",
                "COM.MICROSOFT.MODE.SNGL([.A1:.A3])",
            ),
            ("Tax.Rate*2", "Tax.Rate*2"),
            ("_Total", "_Total"),
            ("MAX(A1,MIN(B1,4))", "MAX([.A1];MIN([.B1];4))"),
            ("CEILING(3,2)", "COM.MICROSOFT.CEILING(3;2)"),
            ("FLOOR(3,2)", "COM.MICROSOFT.FLOOR(3;2)"),
            (
                "_xlfn.CEILING.MATH(-3,2)",
                "COM.MICROSOFT.CEILING.MATH(-3;2)",
            ),
            ("_xlfn.FLOOR.PRECISE(1)", "COM.MICROSOFT.FLOOR.PRECISE(1)"),
            ("_xlfn.IFNA(A1,2)", "IFNA([.A1];2)"),
            ("_xlfn.FORMULATEXT(A1)", "FORMULA([.A1])"),
            ("NORMSDIST(0)", "LEGACY.NORMSDIST(0)"),
            ("CHITEST(A1,B2)", "LEGACY.CHITEST([.A1];[.B2])"),
            (
                "_xlfn.XLOOKUP(1,A:A,B:B)",
                "COM.MICROSOFT.XLOOKUP(1;[.A:.A];[.B:.B])",
            ),
        ];
        for (source, expected) in cases {
            let parsed = text::parse(source).unwrap_or_else(|e| panic!("{source}: {e:?}"));
            assert_eq!(formula(&parsed), Ok(format!("of:={expected}")), "{source}");
        }
        // BIFF readers can supply names without the text parser's normalization.
        for (name, expected) in [
            ("sUm", "SUM"),
            ("_XlFn._xLwS.nOrM.s.DiSt", "COM.MICROSOFT.NORM.S.DIST"),
            ("_XLFN.f.InV", "FINV"),
            ("_XLFN.logNoRm.InV", "COM.MICROSOFT.LOGNORM.INV"),
            ("_xlfn.FORECAST.LINEAR", "COM.MICROSOFT.FORECAST.LINEAR"),
        ] {
            let mut printed = String::new();
            function(&mut printed, name).unwrap();
            assert_eq!(printed, expected);
        }
        for name in ["_Total", "Tax.Rate", "RCC", "Réserve2"] {
            assert!(valid_name(name), "{name}");
        }
        for name in [
            "", ".rate", "2rate", r"\rate", "R1C1", "C", "R", "A1", "TRUE", "tax rate",
        ] {
            assert!(!valid_name(name), "{name}");
        }
        let binary = |op, l, r| Expr::Binary(op, Box::new(l), Box::new(r));
        let add = binary(BinaryOp::Add, Expr::Number(1.), Expr::Number(2.));
        assert_eq!(
            formula(&binary(BinaryOp::Mul, add, Expr::Number(3.))).unwrap(),
            "of:=(1+2)*3"
        );
        assert_eq!(
            formula(&Expr::Structured("T[col]".into())),
            Err(Reason::ReferenceNotTranslatable)
        );
        assert_eq!(
            formula(&text::parse("_xlfn.UNKNOWN(1)").unwrap()),
            Err(Reason::FunctionNotAvailable)
        );
    }
}
