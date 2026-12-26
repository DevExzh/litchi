//! OfficeCLI also spells an equation's LaTeX source `formula`.
use crate::{Code, Error, Key, Props, Result};
use std::borrow::Cow;

/// Normalize only after the format has identified an equation. Keep the
/// registry and all read projections on the canonical spelling.
///
/// A `formula` that cannot be used is an unsupported property under the name
/// the caller gave it, so that it can be left out: when another source is
/// given too, or when this build does not write LaTeX (`writes_latex`).
pub(super) fn inputs<'a>(props: &'a Props<'_>, writes_latex: bool) -> Result<Cow<'a, Props<'a>>> {
    // An unavailable object source cannot compete with an available native
    // one. Warning mode must see the object key first, in either key order.
    #[cfg(not(feature = "equation"))]
    if let Some((key, _)) = props
        .iter()
        .find(|(key, _)| key.eq_ignore_ascii_case("mtef") || key.eq_ignore_ascii_case("progId"))
    {
        return Err(unavailable(key.as_str()));
    }
    for (key, value) in props.iter() {
        if (key.eq_ignore_ascii_case("latex") || key.eq_ignore_ascii_case("formula"))
            && value.as_text().is_some_and(|text| text.trim().is_empty())
        {
            return Err(
                Error::new(Code::InvalidValue, "the LaTeX equation is empty")
                    .with_property_wire(key.as_str()),
            );
        }
    }
    let Some(formula) = props.get(Key::wire("formula")) else {
        return Ok(Cow::Borrowed(props));
    };
    let latex = props.get(Key::wire("latex"));
    let other = latex.is_some_and(|v| v != formula)
        || ["omml", "mtef"]
            .into_iter()
            .any(|name| props.get(Key::wire(name)).is_some());
    let mut result = Props::with_capacity(props.len());
    let mut seen = false;
    for (key, value) in props.iter() {
        if key.eq_ignore_ascii_case("formula") {
            if seen || other || !writes_latex {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    if writes_latex {
                        "the equation has another source: give one of formula, latex, omml and mtef"
                    } else {
                        "writing equations from LaTeX needs the equation feature"
                    },
                )
                .with_property_wire(key.as_str()));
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

#[cfg(not(feature = "equation"))]
pub(super) fn unavailable(key: &str) -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "writing this equation property needs the equation feature",
    )
    .with_property_wire(key)
    .with_suggestion("build litchi-cli with --features equation")
}
