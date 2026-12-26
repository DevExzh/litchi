//! OpenFormula expressions (ODF 1.3 part 4, chapter 5).

use std::fmt::Write as _;

use super::{
    BinaryOp, CellRef, Constant, ErrorValue, Expr, Function, NameRef, Reference, SheetScope,
    Target, UnaryOp, text,
};

/// Why an expression has no OpenFormula text.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Untranslatable {
    /// A constant, name or error that OpenFormula does not have.
    Formula,
    /// A structured reference or one to another workbook.
    Reference,
    /// A function that OpenFormula does not have.
    Function,
}

type Printed<T> = Result<T, Untranslatable>;

/// Whether a function of this upper-case name can be written.
type IsFunction = fn(&str) -> bool;

/// Which functions keep their name.
#[derive(Clone, Copy)]
struct Functions {
    /// Before names of Excel are translated.
    first: IsFunction,
    /// Among those without a translation.
    last: IsFunction,
    expand_beta: bool,
}

/// The OpenFormula text of `expr` with its `of:=` prefix. Functions of Excel
/// that OpenFormula lacks get the names that LibreOffice and Excel write; any
/// other function has to satisfy `is_function`.
///
/// # Errors
///
/// Returns what OpenFormula cannot express.
pub fn formula(expr: &Expr, is_function: IsFunction) -> Printed<String> {
    formula_keeping(expr, |_| false, is_function)
}

/// Like [`formula`], but a function that satisfies `keeps` has its
/// OpenFormula meaning already: `CEILING` and `FDIST` stay, although they
/// calculate something else in Excel.
///
/// # Errors
///
/// Returns what OpenFormula cannot express.
pub fn formula_keeping(expr: &Expr, keeps: IsFunction, is_function: IsFunction) -> Printed<String> {
    let functions = Functions {
        first: keeps,
        last: is_function,
        expand_beta: true,
    };
    render(expr, functions)
}

fn render(expr: &Expr, functions: Functions) -> Printed<String> {
    let mut output = String::with_capacity(32);
    output.push_str("of:=");
    let mut expanded = false;
    let mut pending = Vec::with_capacity(16);
    expression(&mut output, expr, 0, &mut pending, functions)?;
    while let Some(step) = pending.pop() {
        match step {
            Step::Expr(expr, minimum) => {
                expression(&mut output, expr, minimum, &mut pending, functions)?;
            },
            Step::Text(text) => output.push_str(text),
            Step::Beta(args) => {
                output.push(';');
                pending.push(Step::BetaDensity(output.len()));
                output.push_str("BETADIST(");
                beta_bounds(args, &mut pending);
                for i in (0..3).rev() {
                    pending.push(Step::Expr(&args[i], 0));
                    if i > 0 {
                        pending.push(Step::Text(";"));
                    }
                }
            },
            Step::BetaDensity(start) => {
                expanded = true;
                let end = output.len();
                output.push_str("TRUE());");
                output.extend_from_within(start..end);
                output.push_str("FALSE())");
            },
        }
        // Nested branches duplicate their arguments. Retry once with the
        // compact extension spelling before exceeding the formula budget.
        if expanded && output.len() > 8_000 {
            return render(
                expr,
                Functions {
                    expand_beta: false,
                    ..functions
                },
            );
        }
    }
    Ok(output)
}

/// What remains to be written, last first: an expression with the lowest
/// precedence it can have without parentheses, or text.
enum Step<'a> {
    Expr(&'a Expr, u8),
    Text(&'static str),
    Beta(&'a [Expr]),
    BetaDensity(usize),
}

/// Write an expression down to the end of its first operand and queue the
/// rest.
#[inline(never)]
fn expression<'a>(
    out: &mut String,
    mut expr: &'a Expr,
    mut minimum: u8,
    pending: &mut Vec<Step<'a>>,
    functions: Functions,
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
                pending.push(Step::Text(")"));
                let args = function(out, name, functions, args, pending)?;
                out.push('(');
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
                return Err(Untranslatable::Formula);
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
                        Constant::Empty => return Err(Untranslatable::Formula),
                    }
                }
            }
            out.push('}');
        },
        Expr::Reference(reference) => reference_text(out, reference)?,
        Expr::Name(name) => defined_name(out, name)?,
        Expr::Structured(_) => return Err(Untranslatable::Reference),
        _ => return Err(Untranslatable::Function),
    }
    Ok(())
}

#[inline(never)]
fn number(out: &mut String, n: f64) -> Printed<()> {
    if !n.is_finite() {
        return Err(Untranslatable::Formula);
    }
    out.push_str(&text::number(n));
    Ok(())
}

#[inline(never)]
fn boolean(out: &mut String, value: bool) {
    out.push_str(if value { "TRUE()" } else { "FALSE()" });
}

/// The text of an error value.
///
/// # Errors
///
/// Refuses the errors that only Excel has.
pub fn error_literal(value: ErrorValue) -> Printed<&'static str> {
    match value {
        ErrorValue::GettingData | ErrorValue::Spill | ErrorValue::Calc => {
            Err(Untranslatable::Formula)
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

/// The sheet of a reference. Explicit Excel sheet qualifiers stay fixed when
/// a formula is filled.
#[must_use]
pub fn sheet_name(name: &str) -> String {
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
        _ => return Err(Untranslatable::Reference),
    };
    let (first, last) = match reference.target {
        Target::Cell(cell) => (cell, last_sheet.map(|_| cell)),
        Target::Area(a, b) | Target::Rows(a, b) | Target::Columns(a, b) => (a, Some(b)),
        Target::Error => return Err(Untranslatable::Reference),
    };
    out.push('[');
    let endpoint = |out: &mut String, sheet: Option<&String>, cell: CellRef| -> Printed<()> {
        if let Some(sheet) = sheet {
            // A binary reader can retain the external workbook qualifier
            // inside the sheet token. Brackets cannot occur in an Excel tab name.
            if sheet.contains(['[', ']']) {
                return Err(Untranslatable::Reference);
            }
            out.push_str(&sheet_name(sheet));
        }
        out.push('.');
        if !matches!(reference.target, Target::Rows(..)) {
            if cell.column > super::MAX_COLUMN {
                return Err(Untranslatable::Reference);
            }
            if cell.column_absolute {
                out.push('$');
            }
            out.push_str(&text::column_letters(cell.column));
        }
        if !matches!(reference.target, Target::Columns(..)) {
            if cell.row > super::MAX_ROW {
                return Err(Untranslatable::Reference);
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

/// Whether OpenFormula can use `name` as the name of a range or expression.
#[must_use]
pub fn valid_name(name: &str) -> bool {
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
        return Err(Untranslatable::Formula);
    }
    match &name.scope {
        SheetScope::Local => {},
        SheetScope::Sheet(sheet) => {
            if sheet.contains(['[', ']']) {
                return Err(Untranslatable::Reference);
            }
            let _ = write!(out, "$'{}'.", sheet.replace('\'', "''"));
        },
        _ => return Err(Untranslatable::Reference),
    }
    out.push_str(&name.name);
    Ok(())
}

fn beta_bounds<'a>(args: &'a [Expr], pending: &mut Vec<Step<'a>>) {
    for (i, default) in [(5, "1"), (4, "0")] {
        pending.push(Step::Text(";"));
        pending.push(match args.get(i) {
            None | Some(Expr::Missing) => Step::Text(default),
            Some(bound) => Step::Expr(bound, 0),
        });
    }
    pending.push(Step::Text(";"));
}

fn function<'a>(
    out: &mut String,
    name: &str,
    functions: Functions,
    args: &'a [Expr],
    pending: &mut Vec<Step<'a>>,
) -> Printed<&'a [Expr]> {
    let uppercase;
    let name = if name.bytes().any(|c| c.is_ascii_lowercase()) {
        uppercase = name.to_ascii_uppercase();
        uppercase.as_str()
    } else {
        name
    };
    if (functions.first)(name) {
        out.push_str(name);
        return Ok(args);
    }
    let short = without_prefix(name);
    // Excel puts the cumulative flag before the optional bounds. OpenFormula
    // puts it last. Schedule the tail in reverse, including omitted bounds.
    if let ("BETA.DIST", 4..=6) = (short, args.len()) {
        // Excel moves the last token into the fourth argument on import.
        // A multi-token condition must stay outside the distribution.
        if !matches!(args[3], Expr::Bool(_) | Expr::Number(_) | Expr::Missing) {
            if !functions.expand_beta {
                out.push_str("COM.MICROSOFT.BETA.DIST");
                return Ok(args);
            }
            out.push_str("IF");
            pending.push(Step::Beta(args));
            return Ok(&args[3..4]);
        }
        out.push_str("BETADIST");
        pending.push(Step::Expr(&args[3], 0));
        beta_bounds(args, pending);
        return Ok(&args[..3]);
    }
    // With the default mode, PRECISE also accepts a negative number
    // and a positive significance in Calc.
    if matches!(short, "CEILING.MATH" | "FLOOR.MATH")
        && (args.len() <= 2
            || matches!(
                args,
                [_, _, Expr::Number(0.0) | Expr::Bool(false) | Expr::Missing]
            ))
    {
        out.push_str(if short == "CEILING.MATH" {
            "COM.MICROSOFT.CEILING.PRECISE"
        } else {
            "COM.MICROSOFT.FLOOR.PRECISE"
        });
        return Ok(&args[..args.len().min(2)]);
    }
    if let Some((prefix, name)) = renamed(short) {
        out.push_str(prefix);
        out.push_str(name);
    } else if (functions.last)(short) {
        out.push_str(short);
    } else {
        return Err(Untranslatable::Function);
    }
    Ok(args)
}

fn without_prefix(name: &str) -> &str {
    let name = name.strip_prefix("_XLFN.").unwrap_or(name);
    name.strip_prefix("_XLWS.").unwrap_or(name)
}

/// Whether the function of this upper-case name in Excel has another name in
/// OpenFormula.
#[must_use]
pub fn is_renamed(name: &str) -> bool {
    renamed(without_prefix(name)).is_some()
}

/// Whether the upper-case Excel function has an unambiguous Microsoft
/// extension name in OpenFormula, independent of its arguments.
#[must_use]
pub fn is_microsoft_extension(name: &str) -> bool {
    !matches!(
        name,
        "BETA.DIST" | "CEILING.MATH" | "FLOOR.MATH" | "CEILING" | "FLOOR"
    ) && matches!(renamed(name), Some(("COM.MICROSOFT.", _)))
}

/// The prefix and the name in OpenFormula of a function of Excel.
fn renamed(name: &str) -> Option<(&'static str, &str)> {
    Some(match name {
        "FORMULATEXT" => ("", "FORMULA"),
        "SKEW.P" => ("", "SKEWP"),
        "DBCS" => ("", "JIS"),
        "USDOLLAR" => ("", "DOLLAR"),
        "F.DIST" => ("", "FDIST"),
        "F.INV" => ("", "FINV"),
        "CHIDIST" | "CHIINV" | "CHITEST" | "FDIST" | "FINV" | "NORMSDIST" | "NORMSINV"
        | "TDIST" => ("LEGACY.", name),
        "AGGREGATE"
        | "BAHTTEXT"
        | "BETA.DIST"
        | "CEILING"
        | "CEILING.MATH"
        | "CEILING.PRECISE"
        | "CONCAT"
        | "CONFIDENCE.T"
        | "COVARIANCE.S"
        | "ERF.PRECISE"
        | "F.TEST"
        | "FLOOR"
        | "FLOOR.MATH"
        | "FLOOR.PRECISE"
        | "FORECAST.ETS"
        | "FORECAST.ETS.CONFINT"
        | "FORECAST.ETS.SEASONALITY"
        | "FORECAST.ETS.STAT"
        | "IFS"
        | "ISO.CEILING"
        | "MAXIFS"
        | "MINIFS"
        | "MODE.MULT"
        | "NEGBINOM.DIST"
        | "NETWORKDAYS.INTL"
        | "NORM.S.DIST"
        | "PERCENTILE.EXC"
        | "PERCENTRANK.EXC"
        | "QUARTILE.EXC"
        | "RANK.AVG"
        | "SWITCH"
        | "T.DIST"
        | "T.DIST.2T"
        | "T.DIST.RT"
        | "T.INV"
        | "T.TEST"
        | "TEXTJOIN"
        | "WORKDAY.INTL"
        | "XLOOKUP"
        | "XMATCH" => ("COM.MICROSOFT.", name),
        _ if name.contains('.') => {
            let i = EXCEL_ALIASES
                .binary_search_by_key(&name, |&(excel, _)| excel)
                .ok()?;
            ("", EXCEL_ALIASES[i].1)
        },
        _ => return None,
    })
}

/// Excel imports these functions under their OpenFormula names. Older
/// Excel functions can share a spelling, so the mapping is one-way.
static EXCEL_ALIASES: &[(&str, &str)] = &[
    ("BETA.INV", "BETAINV"),
    ("BINOM.DIST", "BINOMDIST"),
    ("BINOM.INV", "CRITBINOM"),
    ("CHISQ.DIST", "CHISQDIST"),
    ("CHISQ.DIST.RT", "LEGACY.CHIDIST"),
    ("CHISQ.INV", "CHISQINV"),
    ("CHISQ.INV.RT", "LEGACY.CHIINV"),
    ("CHISQ.TEST", "LEGACY.CHITEST"),
    ("CONFIDENCE.NORM", "CONFIDENCE"),
    ("COVARIANCE.P", "COVAR"),
    ("ERFC.PRECISE", "ERFC"),
    ("EXPON.DIST", "EXPONDIST"),
    ("F.DIST.RT", "LEGACY.FDIST"),
    ("F.INV.RT", "LEGACY.FINV"),
    ("FORECAST.LINEAR", "FORECAST"),
    ("GAMMA.DIST", "GAMMADIST"),
    ("GAMMA.INV", "GAMMAINV"),
    ("GAMMALN.PRECISE", "GAMMALN"),
    ("HYPGEOM.DIST", "HYPGEOMDIST"),
    ("LOGNORM.DIST", "LOGNORMDIST"),
    ("LOGNORM.INV", "LOGINV"),
    ("MODE.SNGL", "MODE"),
    ("NORM.DIST", "NORMDIST"),
    ("NORM.INV", "NORMINV"),
    ("NORM.S.INV", "LEGACY.NORMSINV"),
    ("PERCENTILE.INC", "PERCENTILE"),
    ("PERCENTRANK.INC", "PERCENTRANK"),
    ("POISSON.DIST", "POISSON"),
    ("QUARTILE.INC", "QUARTILE"),
    ("RANK.EQ", "RANK"),
    ("STDEV.P", "STDEVP"),
    ("STDEV.S", "STDEV"),
    ("T.INV.2T", "TINV"),
    ("VAR.P", "VARP"),
    ("VAR.S", "VAR"),
    ("WEIBULL.DIST", "WEIBULL"),
    ("Z.TEST", "ZTEST"),
];
