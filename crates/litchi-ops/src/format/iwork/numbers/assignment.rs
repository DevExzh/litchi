//! Numbers cell assignments with an explicit formula cache.

use super::{CellWrite, Code, Props, Result, cached_value, formula_expression, refusal};

/// Parse the one cached-formula assignment in a property list before any
/// cell changes are staged.  The last formula/cache key wins, matching the
/// ordered property-list contract while preserving the relative order of
/// unrelated assignments.
pub(super) fn cached_formula_write(props: &Props<'_>) -> Result<Option<(usize, CellWrite)>> {
    if !props
        .iter()
        .any(|(key, _)| key.eq_ignore_ascii_case("cachedValue"))
    {
        return Ok(None);
    }
    let pair_index = props
        .iter()
        .enumerate()
        .filter(|(_, (key, _))| {
            key.eq_ignore_ascii_case("formula") || key.eq_ignore_ascii_case("cachedValue")
        })
        .map(|(index, _)| index)
        .fold(None, |_, index| Some(index))
        .expect("cachedValue key found while building cached formula");
    let Some(formula) = props.get(crate::Key::wire("formula")) else {
        return Err(refusal(
            Code::InvalidArgument,
            "`cachedValue` requires a non-null `formula` in the same cell assignment",
        )
        .with_property_wire("cachedValue".to_owned()));
    };
    let Some(expression) = formula_expression(formula)? else {
        return Err(refusal(
            Code::InvalidArgument,
            "`cachedValue` requires a non-null `formula` in the same cell assignment",
        )
        .with_property_wire("cachedValue".to_owned()));
    };
    let cached = cached_value(
        props
            .get(crate::Key::wire("cachedValue"))
            .expect("cachedValue key found while building cached formula"),
    )?;
    Ok(Some((
        pair_index,
        CellWrite::FormulaCached { expression, cached },
    )))
}
