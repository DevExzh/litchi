//! OfficeCLI also spells an equation's LaTeX source `formula`.
use crate::{Code, Error, Key, Props, Result};
use std::borrow::Cow;

/// Normalize only after the format has identified an equation. Keep the
/// registry and all read projections on the canonical spelling.
pub(super) fn inputs<'a>(props: &'a Props<'_>) -> Result<Cow<'a, Props<'a>>> {
    let Some(formula) = props.get(Key::wire("formula")) else {
        return Ok(Cow::Borrowed(props));
    };
    let latex = props.get(Key::wire("latex"));
    let mut result = Props::with_capacity(props.len());
    let mut seen = false;
    for (key, value) in props.iter() {
        if key.eq_ignore_ascii_case("formula") {
            if seen || latex.is_some_and(|v| v != formula) {
                return Err(
                    Error::new(Code::InvalidArgument, "specify one equation formula")
                        .with_property_wire(key.as_str()),
                );
            }
            seen = true;
            if latex.is_none() {
                result.push(Key::wire("latex"), value.reborrow());
            }
        } else {
            result.push(key.reborrow(), value.reborrow());
        }
    }
    Ok(Cow::Owned(result))
}
