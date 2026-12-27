//! Functions BIFF8 calls through a name. Excel uses an external name for
//! the Analysis ToolPak and a hidden workbook name for later functions.

use crate::error::{Error, Result};
use litchi_sheet::formula::{Expr, Function, functions, open};

pub(crate) fn toolpak(name: &str) -> bool {
    functions::biff12_by_name(name).is_some_and(|(id, ..)| (384..=476).contains(&id))
}

// Functions following the last Ftab entry. Excel counts the name itself
// among the 30 arguments of PtgFuncVar.
static LATER: &[(&str, u8, u8)] = &[
    ("AGGREGATE", 3, 29),
    ("CONCAT", 1, 29),
    ("IFS", 2, 28),
    ("MAXIFS", 3, 29),
    ("MINIFS", 3, 29),
    ("IFNA", 2, 2),
    ("SWITCH", 3, 29),
    ("TEXTJOIN", 3, 29),
    ("XLOOKUP", 3, 6),
    ("XMATCH", 2, 4),
    ("ISFORMULA", 1, 1),
    ("BITAND", 2, 2),
    ("BITOR", 2, 2),
    ("BITXOR", 2, 2),
    ("BITLSHIFT", 2, 2),
    ("BITRSHIFT", 2, 2),
    ("ACOT", 1, 1),
    ("ACOTH", 1, 1),
    ("ARABIC", 1, 1),
    ("BASE", 2, 3),
    ("BINOM.DIST.RANGE", 3, 4),
    ("COMBINA", 2, 2),
    ("COT", 1, 1),
    ("COTH", 1, 1),
    ("CSC", 1, 1),
    ("CSCH", 1, 1),
    ("DECIMAL", 2, 2),
    ("ENCODEURL", 1, 1),
    ("FILTERXML", 2, 2),
    ("GAMMA", 1, 1),
    ("GAUSS", 1, 1),
    ("IMCOSH", 1, 1),
    ("IMCOT", 1, 1),
    ("IMCSC", 1, 1),
    ("IMCSCH", 1, 1),
    ("IMSEC", 1, 1),
    ("IMSECH", 1, 1),
    ("IMSINH", 1, 1),
    ("IMTAN", 1, 1),
    ("MUNIT", 1, 1),
    ("PDURATION", 3, 3),
    ("PERMUTATIONA", 2, 2),
    ("PHI", 1, 1),
    ("RRI", 3, 3),
    ("SEC", 1, 1),
    ("SECH", 1, 1),
    ("WEBSERVICE", 1, 1),
    ("XOR", 1, 29),
    ("RANDARRAY", 0, 5),
    ("VALUETOTEXT", 1, 2),
    ("ARRAYTOTEXT", 1, 2),
    ("SINGLE", 1, 1),
    ("SHEET", 0, 1),
    ("SHEETS", 0, 1),
    ("DAYS", 2, 2),
    ("ISOWEEKNUM", 1, 1),
    ("UNICHAR", 1, 1),
    ("UNICODE", 1, 1),
    ("NUMBERVALUE", 1, 3),
    ("FORMULATEXT", 1, 1),
    ("SEQUENCE", 1, 4),
    ("UNIQUE", 1, 3),
    ("SORTBY", 2, 29),
    ("_xlws.FILTER", 2, 3),
    ("_xlws.SORT", 1, 4),
    ("TEXTBEFORE", 2, 6),
    ("TEXTAFTER", 2, 6),
    ("TEXTSPLIT", 2, 6),
    ("VSTACK", 1, 29),
    ("HSTACK", 1, 29),
    ("TAKE", 2, 3),
    ("DROP", 2, 3),
    ("CHOOSECOLS", 2, 29),
    ("CHOOSEROWS", 2, 29),
    ("TOCOL", 1, 3),
    ("TOROW", 1, 3),
    ("WRAPCOLS", 2, 3),
    ("WRAPROWS", 2, 3),
    ("EXPAND", 2, 4),
];

pub(crate) fn signature(bare: &str) -> Option<(u16, u8, u8)> {
    functions::biff12_by_name(bare)
        .filter(|(i, ..)| *i >= 380)
        .or_else(|| {
            LATER
                .iter()
                .find(|(n, ..)| *n == bare)
                .map(|&(_, min, max)| (0, min, max))
        })
        .or_else(|| open::is_renamed(bare).then_some((0, 1, 29)))
}

pub(super) fn validate(expr: &mut Expr) -> Result<()> {
    let mut result = Ok(());
    expr.walk_mut(&mut |node| {
        let Expr::Call(Function::Named(name), args) = node else {
            return;
        };
        if functions::biff8_by_name(name).is_some() || result.is_err() {
            return;
        }
        let bare = name.strip_prefix("_xlfn.").unwrap_or(name);
        let bare = match bare {
            "FILTER" => "_xlws.FILTER",
            "SORT" => "_xlws.SORT",
            _ => bare,
        };
        let arity = signature(bare);
        let Some((_, min, max)) = arity else {
            result = Err(Error::UnsupportedFeature(format!(
                "unsupported XLS function '{bare}'"
            )));
            return;
        };
        let n = args.len();
        if !(usize::from(min)..=usize::from(max.min(29))).contains(&n)
            || match bare {
                "IFS" | "COUNTIFS" => !n.is_multiple_of(2),
                "SUMIFS" | "AVERAGEIFS" | "MINIFS" | "MAXIFS" => n.is_multiple_of(2),
                _ => false,
            }
        {
            result = Err(Error::InvalidFormula(format!(
                "{bare} argument count {n} is invalid for BIFF8 (expected {min} to {})",
                max.min(29)
            )));
        }
        if bare != name.as_str() {
            *name = bare.to_owned();
        }
    });
    result
}
