//! Shared spreadsheet vocabulary and allocation-free coordinate labels.

#[cfg(any(feature = "xls", feature = "xlsb", feature = "xlsx"))]
pub(crate) mod autofit;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod cell_add;
pub(crate) mod cell_type;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod chart;
#[cfg(any(feature = "xls", feature = "xlsb", feature = "xlsx", feature = "ods"))]
pub(crate) mod date;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
pub(crate) mod detected;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
pub(crate) mod dimensions;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod drawing;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod feature;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod fill;
pub(crate) mod formula_input;
mod label;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod links;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls", feature = "ods"))]
pub(crate) mod merge;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod merge_value;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod objects;
#[cfg(any(feature = "xls", feature = "xlsx", feature = "xlsb"))]
#[path = "objects/pivot.rs"]
pub(crate) mod pivot;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls", feature = "ods"))]
pub(crate) mod rule_cell;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
pub(crate) mod rule_formula;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "ods", feature = "xls"))]
pub(crate) mod runs;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod settings;
pub(crate) mod spec;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
pub(crate) mod table;
pub(crate) use label::Label;

/// Excel's declaration kind describes a procedure. Volatility is a
/// property of calls in the formula body.
#[cfg(any(feature = "xls", feature = "xlsx", feature = "xlsb"))]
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

/// XLS and ODS root properties spell a UTC clock with a space and UTC suffix.
#[cfg(any(feature = "xls", feature = "ods"))]
pub(crate) fn utc_text(
    stamp: litchi_core::metadata::Timestamp,
) -> Option<crate::node::Value<'static>> {
    if !stamp.is_utc() {
        return None;
    }
    let mut text = stamp.clock().to_string();
    if let Some(separator) = text.find('T') {
        text.replace_range(separator..=separator, " ");
    }
    text.push_str(" UTC");
    Some(crate::node::Value::Text(std::borrow::Cow::Owned(text)))
}

#[cfg(all(test, any(feature = "xls", feature = "ods")))]
#[test]
fn workbook_timestamps_keep_the_utc_suffix() {
    let stamp = "2020-02-03T00:30:00.4+01:00".parse().unwrap();
    let Some(crate::node::Value::Text(value)) = utc_text(stamp) else {
        panic!("missing UTC property")
    };
    assert_eq!(value, "2020-02-02 23:30:00.400 UTC");
    assert!(utc_text("2020-02-03T00:30:00".parse().unwrap()).is_none());
}
