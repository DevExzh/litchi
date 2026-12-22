//! Shared spreadsheet vocabulary and allocation-free coordinate labels.

#[cfg(any(feature = "xls", feature = "xlsb"))]
pub(crate) mod autofit;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod cell_add;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
pub(crate) mod detected;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
pub(crate) mod dimensions;
mod label;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod links;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod objects;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod settings;
pub(crate) mod spec;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod table;
pub(crate) use label::Label;

/// Excel's declaration kind describes a procedure. Volatility is a
/// property of calls in the formula body.
#[cfg(any(feature = "xls", feature = "xlsx"))]
pub(crate) fn volatile(formula: &str) -> bool {
    use litchi_sheet::formula::{Expr, Function, functions, text};
    let Ok(expr) = text::parse(formula) else {
        return false;
    };
    let mut volatile = false;
    expr.walk(&mut |node| {
        if let Expr::Call(Function::Named(name), _) = node {
            volatile |= functions::biff8_by_name(name).is_some_and(|f| f.volatile);
        }
    });
    volatile
}
