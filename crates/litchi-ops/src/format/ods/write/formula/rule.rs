//! The formulas of validations and conditions, which a read shows with the
//! references of Excel.

use litchi_ods::advanced::sheet_features::{from_odff, to_odff};
use litchi_ods::codec::formula::pieces::pieces;

use super::excel;

/// The text that the file stores for a formula. One that only Excel can have
/// written is translated; in every other the references get brackets, and the
/// rest stays.
pub(in crate::format::ods) fn stored(formula: &str) -> String {
    excel::rule(formula).unwrap_or_else(|| to_odff(formula))
}

/// The formula as a read shows it: with commas between the arguments if
/// [`stored`] makes the same formula of that, else with the separators of the
/// file. `CEILING` and `FDIST`, for example, mean something else in Excel.
pub(in crate::format::ods) fn shown(stored: &str) -> String {
    let kept = from_odff(stored);
    if kept.contains("COM.MICROSOFT.")
        && let Some(short) = excel_names(&kept)
        && same(&self::stored(&short), stored)
    {
        return short;
    }
    match excel::with_commas(&kept) {
        Some(commas) if same(&self::stored(&commas), stored) => commas,
        _ => kept,
    }
}

/// Whether two stored formulas differ only in spaces and in the `$` before
/// the names of sheets.
fn same(left: &str, right: &str) -> bool {
    let plain = |formula: &str| {
        let formula = formula.strip_prefix("of:").unwrap_or(formula);
        let mut out = String::with_capacity(formula.len());
        for piece in pieces(formula.strip_prefix('=').unwrap_or(formula)) {
            if piece.text.starts_with('[') {
                out.push_str(&piece.text.replace("[$", "[").replace(":$", ":"));
            } else if !piece.text.trim().is_empty() {
                out.push_str(piece.text);
            }
        }
        out
    };
    plain(left) == plain(right)
}

/// Use the Excel spelling only when writing it back yields the original token.
/// Legacy aliases such as STDEV can also have been entered as such.
pub(in crate::format::ods) fn cell(formula: &str) -> std::borrow::Cow<'_, str> {
    if let Some(short) = formula.strip_prefix("of:=COM.MICROSOFT.") {
        if excel::extension(short) {
            return short.into();
        }
        if !short.contains("COM.MICROSOFT.")
            && !short
                .split_once('(')
                .is_some_and(|(name, _)| litchi_sheet::formula::open::is_microsoft_extension(name))
        {
            return formula.into();
        }
    }
    if formula.contains("COM.MICROSOFT.")
        && let Some(short) = excel_names(&from_odff(formula))
        && !short.contains('!')
        && excel::token(&short, &|_| super::Owner::Nothing).as_deref() == Some(formula)
    {
        return short.into();
    }
    formula.into()
}

fn excel_names(text: &str) -> Option<String> {
    let mut out = String::new();
    let mut start = 0;
    let mut offset = 0;
    for piece in pieces(text) {
        offset += piece.text.len();
        if let Some(name) = piece.text.strip_prefix("COM.MICROSOFT.")
            && text[offset..].starts_with('(')
            && !litchi_ods::codec::formula::is_valid_function(name)
        {
            out.push_str(&text[start..offset - piece.text.len()]);
            start = offset - name.len();
        }
    }
    if start == 0 {
        return None;
    }
    out.push_str(&text[start..]);
    Some(excel::with_commas(&out).unwrap_or(out))
}
