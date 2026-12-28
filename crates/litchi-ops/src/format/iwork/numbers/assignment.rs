//! Numbers cell assignments with an explicit formula cache.

use super::{CellWrite, Code, Props, Result, cached_value, formula_expression, refusal};

/// Parse the one cached-formula assignment in a property list before any
/// cell changes are staged. Apply the pair at the later key, preserving
/// the relative order of unrelated assignments.
pub(super) fn cached_formula_write(
    props: &Props<'_>,
    targets: &super::Targets<'_>,
) -> Result<Option<(usize, CellWrite)>> {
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
    let Some(formula) = props
        .get(crate::Key::wire("formula"))
        .filter(|v| !v.is_null())
    else {
        return Err(refusal(
            Code::InvalidArgument,
            "`cachedValue` requires a non-null `formula` in the same cell assignment",
        )
        .with_property_wire("cachedValue".to_owned()));
    };
    if let super::Targets::Nodes(nodes) = targets
        && nodes
            .iter()
            .all(|node| node.item().type_name() != "cell" || same_assignment(node, props))
    {
        return Ok(None);
    }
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

/// A rendered formula and its cache form one assignment. Compare both
/// before asking the authoring parser to compile a possibly read-only formula.
pub(super) fn same_assignment(node: &super::Node<'_>, props: &Props<'_>) -> bool {
    let mut matched = false;
    for (key, value) in props.iter() {
        let name = if key.eq_ignore_ascii_case("formula") {
            "formula"
        } else if key.eq_ignore_ascii_case("cachedValue") {
            "cachedValue"
        } else if key.eq_ignore_ascii_case("value") || key.eq_ignore_ascii_case("text") {
            "value"
        } else {
            continue;
        };
        matched = node
            .item()
            .value(name)
            .is_some_and(|old| same_scalar(old.as_scalar(), value));
        if !matched {
            break;
        }
    }
    matched
}

pub(super) fn same_scalar(old: super::Scalar<'_>, value: &super::PropValue<'_>) -> bool {
    use super::{PropValue, Scalar};
    match (old, value) {
        (Scalar::Text(old), PropValue::Text(new)) => old == new,
        (Scalar::Number(old), PropValue::Number(new)) => old == *new,
        (Scalar::Number(old), PropValue::Int(new)) => {
            super::super::write::cell_integer(*new).is_ok_and(|n| n == old)
        },
        (Scalar::Bool(old), PropValue::Bool(new)) => old == *new,
        _ => false,
    }
}
