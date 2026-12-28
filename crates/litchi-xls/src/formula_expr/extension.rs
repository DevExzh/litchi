//! Functions BIFF8 calls through a name. Excel uses an external name for
//! the Analysis ToolPak and a hidden workbook name for later functions.

use crate::error::{Error, Result};
use litchi_sheet::formula::{Expr, Function, functions};

pub(crate) fn toolpak(name: &str) -> bool {
    functions::biff12_by_name(name).is_some_and(|(id, ..)| (384..=476).contains(&id))
}

use super::{Class, Slot};
use Class::{Array as A, Reference as R, Value as V};

#[derive(Clone, Copy)]
enum Parameters {
    Ftab(u16),
    // As in Excel's token streams, the final argument class repeats.
    Fixed(&'static [Input]),
    Ifs,
    Switch,
    SortBy,
}

#[derive(Clone, Copy)]
enum Input {
    Value,
    Reference,
    Array,
    Vector,
}
use Input::{Array, Reference, Value, Vector};
use Parameters::{Fixed, Ftab, Ifs, SortBy, Switch};

/// Ftab 255 counts the name as one of 30 arguments ([MS-XLS] 2.5.198).
/// [MS-XLSB] 2.5.98.10 describes the individual functions. Excel also
/// distinguishes a range taken by reference from a calculation over it.
#[rustfmt::skip]
static LATER: &[(&str, u8, u8, Parameters, Class)] = &[
    ("ACOT", 1, 1, Fixed(&[Value]), V),
    ("ACOTH", 1, 1, Fixed(&[Value]), V),
    ("AGGREGATE", 3, 29, Fixed(&[Value, Value, Vector]), V),
    ("ARABIC", 1, 1, Fixed(&[Value]), V),
    ("ARRAYTOTEXT", 1, 2, Fixed(&[Array, Value]), V),
    ("BASE", 2, 3, Fixed(&[Value]), V),
    ("BETA.DIST", 4, 6, Fixed(&[Value]), V),
    ("BETA.INV", 3, 5, Fixed(&[Value]), V),
    ("BINOM.DIST", 4, 4, Fixed(&[Value]), V),
    ("BINOM.DIST.RANGE", 3, 4, Fixed(&[Value]), V),
    ("BINOM.INV", 3, 3, Fixed(&[Value]), V),
    ("BITAND", 2, 2, Fixed(&[Value]), V),
    ("BITLSHIFT", 2, 2, Fixed(&[Value]), V),
    ("BITOR", 2, 2, Fixed(&[Value]), V),
    ("BITRSHIFT", 2, 2, Fixed(&[Value]), V),
    ("BITXOR", 2, 2, Fixed(&[Value]), V),
    ("CEILING.MATH", 1, 3, Fixed(&[Value]), V),
    ("CEILING.PRECISE", 1, 2, Fixed(&[Value]), V),
    ("CHISQ.DIST", 3, 3, Fixed(&[Value]), V),
    ("CHISQ.DIST.RT", 2, 2, Fixed(&[Value]), V),
    ("CHISQ.INV", 2, 2, Fixed(&[Value]), V),
    ("CHISQ.INV.RT", 2, 2, Fixed(&[Value]), V),
    ("CHISQ.TEST", 2, 2, Ftab(306), V),
    ("CHOOSECOLS", 2, 29, Fixed(&[Vector, Value]), A),
    ("CHOOSEROWS", 2, 29, Fixed(&[Vector, Value]), A),
    ("COMBINA", 2, 2, Fixed(&[Value]), V),
    ("CONCAT", 1, 29, Fixed(&[Reference]), V),
    ("CONFIDENCE.NORM", 3, 3, Fixed(&[Value]), V),
    ("CONFIDENCE.T", 3, 3, Fixed(&[Value]), V),
    ("COT", 1, 1, Fixed(&[Value]), V),
    ("COTH", 1, 1, Fixed(&[Value]), V),
    ("COVARIANCE.P", 2, 2, Ftab(308), V),
    ("COVARIANCE.S", 2, 2, Ftab(308), V),
    ("CSC", 1, 1, Fixed(&[Value]), V),
    ("CSCH", 1, 1, Fixed(&[Value]), V),
    ("DAYS", 2, 2, Fixed(&[Value]), V),
    ("DECIMAL", 2, 2, Fixed(&[Value]), V),
    ("DROP", 2, 3, Fixed(&[Vector, Value]), R),
    ("ENCODEURL", 1, 1, Fixed(&[Value]), V),
    ("ERF.PRECISE", 1, 1, Fixed(&[Reference]), V),
    ("ERFC.PRECISE", 1, 1, Fixed(&[Reference]), V),
    ("EXPAND", 2, 4, Fixed(&[Array, Value]), A),
    ("EXPON.DIST", 3, 3, Fixed(&[Value]), V),
    ("F.DIST", 4, 4, Fixed(&[Value]), V),
    ("F.DIST.RT", 3, 3, Fixed(&[Value]), V),
    ("F.INV", 3, 3, Fixed(&[Value]), V),
    ("F.INV.RT", 3, 3, Fixed(&[Value]), V),
    ("F.TEST", 2, 2, Ftab(310), V),
    ("FILTERXML", 2, 2, Fixed(&[Value]), A),
    ("FLOOR.MATH", 1, 3, Fixed(&[Value]), V),
    ("FLOOR.PRECISE", 1, 2, Fixed(&[Value]), V),
    ("FORECAST.ETS", 3, 6, Fixed(&[Value, Vector, Vector, Value]), V),
    ("FORECAST.ETS.CONFINT", 3, 7, Fixed(&[Value, Vector, Vector, Value]), V),
    ("FORECAST.ETS.SEASONALITY", 2, 4, Fixed(&[Vector, Vector, Value]), V),
    ("FORECAST.ETS.STAT", 3, 6, Fixed(&[Vector, Vector, Value]), V),
    ("FORECAST.LINEAR", 3, 3, Ftab(309), V),
    ("FORMULATEXT", 1, 1, Fixed(&[Reference]), V),
    ("GAMMA", 1, 1, Fixed(&[Value]), V),
    ("GAMMA.DIST", 4, 4, Fixed(&[Value]), V),
    ("GAMMA.INV", 3, 3, Fixed(&[Value]), V),
    ("GAMMALN.PRECISE", 1, 1, Fixed(&[Value]), V),
    ("GAUSS", 1, 1, Fixed(&[Value]), V),
    ("HSTACK", 1, 29, Fixed(&[Vector]), A),
    ("HYPGEOM.DIST", 5, 5, Fixed(&[Value]), V),
    ("IFNA", 2, 2, Ftab(480), V),
    ("IFS", 2, 28, Ifs, V),
    ("IMCOSH", 1, 1, Fixed(&[Reference]), V),
    ("IMCOT", 1, 1, Fixed(&[Reference]), V),
    ("IMCSC", 1, 1, Fixed(&[Reference]), V),
    ("IMCSCH", 1, 1, Fixed(&[Reference]), V),
    ("IMSEC", 1, 1, Fixed(&[Reference]), V),
    ("IMSECH", 1, 1, Fixed(&[Reference]), V),
    ("IMSINH", 1, 1, Fixed(&[Reference]), V),
    ("IMTAN", 1, 1, Fixed(&[Reference]), V),
    ("ISFORMULA", 1, 1, Fixed(&[Reference]), V),
    ("ISO.CEILING", 1, 2, Fixed(&[Value]), V),
    ("ISOWEEKNUM", 1, 1, Fixed(&[Value]), V),
    ("LOGNORM.DIST", 4, 4, Fixed(&[Value]), V),
    ("LOGNORM.INV", 3, 3, Fixed(&[Value]), V),
    ("MAXIFS", 3, 29, Ftab(482), V),
    ("MINIFS", 3, 29, Ftab(482), V),
    ("MODE.MULT", 1, 29, Ftab(330), A),
    ("MODE.SNGL", 1, 29, Ftab(330), V),
    ("MUNIT", 1, 1, Fixed(&[Value]), A),
    ("NEGBINOM.DIST", 4, 4, Fixed(&[Value]), V),
    ("NETWORKDAYS.INTL", 2, 4, Fixed(&[Reference, Reference, Value, Reference]), V),
    ("NORM.DIST", 4, 4, Fixed(&[Value]), V),
    ("NORM.INV", 3, 3, Fixed(&[Value]), V),
    ("NORM.S.DIST", 2, 2, Fixed(&[Value]), V),
    ("NORM.S.INV", 1, 1, Fixed(&[Value]), V),
    ("NUMBERVALUE", 1, 3, Fixed(&[Value]), V),
    ("PDURATION", 3, 3, Fixed(&[Value]), V),
    ("PERCENTILE.EXC", 2, 2, Ftab(328), V),
    ("PERCENTILE.INC", 2, 2, Ftab(328), V),
    ("PERCENTRANK.EXC", 2, 3, Ftab(329), V),
    ("PERCENTRANK.INC", 2, 3, Ftab(329), V),
    ("PERMUTATIONA", 2, 2, Fixed(&[Value]), V),
    ("PHI", 1, 1, Fixed(&[Value]), V),
    ("POISSON.DIST", 3, 3, Fixed(&[Value]), V),
    ("QUARTILE.EXC", 2, 2, Ftab(327), V),
    ("QUARTILE.INC", 2, 2, Ftab(327), V),
    ("RANDARRAY", 0, 5, Fixed(&[Value]), A),
    ("RANK.AVG", 2, 3, Ftab(216), V),
    ("RANK.EQ", 2, 3, Ftab(216), V),
    ("RRI", 3, 3, Fixed(&[Value]), V),
    ("SEC", 1, 1, Fixed(&[Value]), V),
    ("SECH", 1, 1, Fixed(&[Value]), V),
    ("SEQUENCE", 1, 4, Fixed(&[Value]), A),
    ("SHEET", 0, 1, Fixed(&[Reference]), V),
    ("SHEETS", 0, 1, Fixed(&[Vector]), V),
    ("SINGLE", 1, 1, Fixed(&[Reference]), V),
    ("SKEW.P", 1, 29, Ftab(323), V),
    ("SORTBY", 2, 29, SortBy, A),
    ("STDEV.P", 1, 29, Ftab(193), V),
    ("STDEV.S", 1, 29, Ftab(12), V),
    ("SWITCH", 3, 29, Switch, V),
    ("T.DIST", 3, 3, Fixed(&[Value]), V),
    ("T.DIST.2T", 2, 2, Fixed(&[Value]), V),
    ("T.DIST.RT", 2, 2, Fixed(&[Value]), V),
    ("T.INV", 2, 2, Fixed(&[Value]), V),
    ("T.INV.2T", 2, 2, Fixed(&[Value]), V),
    ("T.TEST", 4, 4, Ftab(316), V),
    ("TAKE", 2, 3, Fixed(&[Vector, Value]), R),
    ("TEXTAFTER", 2, 6, Fixed(&[Value]), V),
    ("TEXTBEFORE", 2, 6, Fixed(&[Value]), V),
    ("TEXTJOIN", 3, 29, Fixed(&[Reference, Value, Reference]), V),
    ("TEXTSPLIT", 2, 6, Fixed(&[Value]), A),
    ("TOCOL", 1, 3, Fixed(&[Vector, Value]), A),
    ("TOROW", 1, 3, Fixed(&[Vector, Value]), A),
    ("UNICHAR", 1, 1, Fixed(&[Value]), V),
    ("UNICODE", 1, 1, Fixed(&[Value]), V),
    ("UNIQUE", 1, 3, Fixed(&[Array, Value]), A),
    ("VALUETOTEXT", 1, 2, Fixed(&[Value]), V),
    ("VAR.P", 1, 29, Ftab(194), V),
    ("VAR.S", 1, 29, Ftab(46), V),
    ("VSTACK", 1, 29, Fixed(&[Vector]), A),
    ("WEBSERVICE", 1, 1, Fixed(&[Value]), V),
    ("WEIBULL.DIST", 4, 4, Fixed(&[Value]), V),
    ("WORKDAY.INTL", 2, 4, Fixed(&[Reference, Reference, Value, Reference]), V),
    ("WRAPCOLS", 2, 3, Fixed(&[Array, Value]), A),
    ("WRAPROWS", 2, 3, Fixed(&[Array, Value]), A),
    ("XLOOKUP", 3, 6, Fixed(&[Value, Vector, Vector, Reference, Value]), R),
    ("XMATCH", 2, 4, Fixed(&[Value, Vector, Value]), V),
    ("XOR", 1, 29, Fixed(&[Reference]), V),
    ("Z.TEST", 2, 3, Ftab(324), V),
    ("_xlws.FILTER", 2, 3, Fixed(&[Vector, Vector, Value]), A),
    ("_xlws.SORT", 1, 4, Fixed(&[Array, Array, Array, Value]), A),
];

#[derive(Clone, Copy)]
pub(crate) struct Signature {
    min: u8,
    max: u8,
    params: Parameters,
    pub(super) returns: Class,
}

pub(crate) fn spelling(name: &str) -> &str {
    let bare = name.strip_prefix("_xlfn.").unwrap_or(name);
    match bare {
        n if n.eq_ignore_ascii_case("FILTER") => "_xlws.FILTER",
        n if n.eq_ignore_ascii_case("SORT") => "_xlws.SORT",
        n if n.as_bytes().iter().any(u8::is_ascii_lowercase) => LATER
            .binary_search_by_key(&n.to_ascii_uppercase().as_str(), |entry| entry.0)
            .map_or(n, |i| LATER[i].0),
        _ => bare,
    }
}

/// Excel can save the Thai functions and RTD through hidden names. Keep
/// reading them, but do not select that encoding for new cell formulas.
pub(crate) fn signature(name: &str) -> Option<Signature> {
    stored_signature(name).filter(|s| !matches!(s.params, Ftab(368..=379)))
}

pub(crate) fn stored_signature(name: &str) -> Option<Signature> {
    if let Ok(index) = LATER.binary_search_by_key(&name, |entry| entry.0) {
        let (_, min, max, params, returns) = LATER[index];
        return Some(Signature {
            min,
            max,
            params,
            returns,
        });
    }
    let f = functions::BIFF12_ONLY.iter().find(|f| f.name == name)?;
    Some(Signature {
        min: f.min,
        max: f.max.min(29),
        params: Ftab(f.index),
        returns: V,
    })
}

impl Signature {
    pub(super) fn argument(self, slot: Slot, class: Class, i: usize) -> Slot {
        let input = match self.params {
            Ftab(index) => {
                return functions::biff12_signature(index).map_or_else(
                    || slot.named_argument(class),
                    |f| slot.argument(&f, class, i),
                );
            },
            Fixed(inputs) => inputs[i.min(inputs.len() - 1)],
            Ifs => {
                if i.is_multiple_of(2) {
                    Value
                } else {
                    Reference
                }
            },
            Switch => {
                if i == 0 || !i.is_multiple_of(2) {
                    Value
                } else {
                    Reference
                }
            },
            SortBy => {
                if i == 0 || !i.is_multiple_of(2) {
                    Array
                } else {
                    Value
                }
            },
        };
        match input {
            Value => slot.operand(),
            Array => slot.vector_argument().operand(),
            Vector => slot.vector_argument(),
            Reference => slot.named_argument(class),
        }
    }
}

pub(super) fn validate(expr: &mut Expr) -> Result<()> {
    let mut result = Ok(());
    let mut check_arrays = false;
    expr.walk_mut(&mut |node| {
        if let Expr::Structured(reference) = node {
            result = Err(Error::UnsupportedFeature(format!(
                "XLS formula cannot write table reference '{reference}'"
            )));
        }
        let Expr::Call(Function::Named(name), args) = node else {
            return;
        };
        if functions::biff8_by_name(name).is_some() || result.is_err() {
            return;
        }
        let bare = spelling(name);
        let arity = signature(bare);
        let Some(Signature {
            min, max, returns, ..
        }) = arity
        else {
            result = Err(Error::UnsupportedFeature(format!(
                "unsupported XLS function '{bare}'"
            )));
            return;
        };
        check_arrays |= returns != V;
        let n = args.len();
        if !(usize::from(min)..=usize::from(max)).contains(&n)
            || match bare {
                "IFS" | "COUNTIFS" => !n.is_multiple_of(2),
                "SUMIFS" | "AVERAGEIFS" | "MINIFS" | "MAXIFS" => n.is_multiple_of(2),
                _ => false,
            }
        {
            result = Err(Error::InvalidFormula(format!(
                "{bare} argument count {n} is invalid for BIFF8 (expected {min} to {max})"
            )));
        }
        if bare != name.as_str() {
            *name = bare.to_owned();
        }
    });
    result?;
    if check_arrays {
        check_spills(expr)?;
    }
    Ok(())
}

// A scalar lookup in a single row or column returns one value when the
// return range runs in the same direction. Other shapes can return a row
// or column, even when the lookup value is a single number.
fn scalar_lookup(args: &[Expr]) -> bool {
    use litchi_sheet::formula::Target;
    fn axes(mut expr: &Expr) -> (bool, bool) {
        while let Expr::Paren(inner) = expr {
            expr = inner;
        }
        match expr {
            Expr::Reference(r) => match r.target {
                Target::Cell(_) => (true, true),
                Target::Area(a, b) => (a.row == b.row, a.column == b.column),
                Target::Rows(a, b) => (a.row == b.row, false),
                Target::Columns(a, b) => (false, a.column == b.column),
                Target::Error => (false, false),
            },
            _ => (false, false),
        }
    }
    let [key, lookup, values, ..] = args else {
        return false;
    };
    let a = axes(lookup);
    let b = axes(values);
    (a.0 && b.0 || a.1 && b.1)
        && (!matches!(key, Expr::Reference(_) | Expr::Paren(_)) || axes(key) == (true, true))
}

// Ordinary BIFF cells cannot own a spill. Only let an array through to
// a consumer which takes the whole result, without an intervening scalar
// operator or function.
fn check_spills(expr: &Expr) -> Result<()> {
    let mut pending = vec![(expr, false)];
    while let Some((node, whole)) = pending.pop() {
        match node {
            Expr::Call(f, args) => {
                let name = match f {
                    Function::Named(n) => n.as_str(),
                    _ => "",
                };
                if !whole
                    && signature(name).is_some_and(|s| s.returns != V)
                    && !(name == "XLOOKUP" && scalar_lookup(args))
                {
                    let name = name.strip_prefix("_xlws.").unwrap_or(name);
                    return Err(Error::UnsupportedFeature(format!(
                        "XLS function {name} can return multiple cells and requires an array formula"
                    )));
                }
                let aggregate = matches!(
                    name,
                    "SUM"
                        | "SUMPRODUCT"
                        | "MAX"
                        | "MIN"
                        | "AVERAGE"
                        | "PRODUCT"
                        | "COUNT"
                        | "COUNTA"
                        | "ROWS"
                        | "COLUMNS"
                );
                pending.extend(args.iter().map(|a| (a, aggregate)));
            },
            Expr::Paren(inner) => pending.push((inner, whole)),
            Expr::Unary(_, inner) | Expr::Percent(inner) => pending.push((inner, false)),
            Expr::Binary(_, a, b) => {
                pending.push((a, false));
                pending.push((b, false));
            },
            _ => {},
        }
    }
    Ok(())
}

#[test]
fn hidden_functions_have_a_sorted_distinct_index() {
    assert!(LATER.windows(2).all(|w| w[0].0 < w[1].0));
    for &(name, min, max, ..) in LATER {
        assert!(functions::biff12_by_name(name).is_none(), "{name}");
        let f = signature(name).unwrap();
        assert_eq!((f.min, f.max), (min, max), "{name}");
    }
    for f in functions::BIFF12_ONLY {
        assert!(matches!(stored_signature(f.name).unwrap().params, Ftab(i) if i == f.index));
        assert_eq!(signature(f.name).is_some(), f.index >= 380, "{}", f.name);
    }
    assert!(signature("SUM").is_none());
}
