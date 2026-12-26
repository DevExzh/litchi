//! OfficeCLI also spells an equation's LaTeX source `formula`.
use crate::node::spec::PropSpec;
use crate::{Code, Error, Key, Props, Result};
use litchi_core::FileFormat;
use std::borrow::Cow;

/// Normalize only after the format has identified an equation. Keep the
/// registry and all read projections on the canonical spelling.
///
/// A `formula` that cannot be used is an unsupported property under the name
/// the caller gave it, so that it can be left out: when another source is
/// given too, or when this build does not write LaTeX.
pub(super) fn inputs<'a>(props: &'a Props<'_>, format: FileFormat) -> Result<Cow<'a, Props<'a>>> {
    // An unavailable object source cannot compete with an available native
    // one. Warning mode must see the object key first, in either key order.
    if !cfg!(feature = "equation")
        && let Some((key, value)) = props
            .iter()
            .find(|(key, _)| key.eq_ignore_ascii_case("mtef") || key.eq_ignore_ascii_case("progId"))
    {
        if key.eq_ignore_ascii_case("mtef") {
            use base64::Engine as _;
            if !value.as_text().is_some_and(|text| {
                base64::engine::general_purpose::STANDARD
                    .decode(text.trim())
                    .is_ok()
            }) {
                return Err(Error::new(Code::InvalidValue, "mtef must be base64")
                    .with_property_wire(key.as_str()));
            }
        }
        if key.eq_ignore_ascii_case("progId")
            && !value
                .as_text()
                .is_some_and(|v| v.trim().eq_ignore_ascii_case("Equation.DSMT4"))
        {
            return Err(Error::new(
                Code::InvalidValue,
                "a new equation object needs Equation.DSMT4",
            )
            .with_property_wire(key.as_str()));
        }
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
    if !writes_latex(format)
        && let Some((key, _)) = props.iter().find(|(key, _)| {
            key.eq_ignore_ascii_case("latex")
                || key.eq_ignore_ascii_case("formula")
                || key.eq_ignore_ascii_case("omml") && !matches!(format, FileFormat::Docx)
        })
    {
        return Err(unavailable(key.as_str()));
    }
    let Some(formula) = props.get(Key::wire("formula")) else {
        return Ok(Cow::Borrowed(props));
    };
    let latex = props.get(Key::wire("latex"));
    // When MTEF is enabled it is a competing source. Silently dropping
    // formula here would create an OLE object instead of native math.
    if cfg!(feature = "equation") && props.get(Key::wire("mtef")).is_some() {
        return Err(Error::new(
            Code::InvalidArgument,
            "an equation takes one of latex, omml and mtef",
        ));
    }
    let other = latex.is_some_and(|v| v != formula) || props.get(Key::wire("omml")).is_some();
    let mut result = Props::with_capacity(props.len());
    let mut seen = false;
    for (key, value) in props.iter() {
        if key.eq_ignore_ascii_case("formula") {
            if seen || other {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "the equation has another source: give one of formula, latex, omml and mtef",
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

pub(crate) const fn writes_latex(format: FileFormat) -> bool {
    (cfg!(feature = "markdown-equations") && matches!(format, FileFormat::Docx))
        || (cfg!(feature = "pptx-math") && matches!(format, FileFormat::Pptx))
        || (cfg!(feature = "equation")
            && matches!(
                format,
                FileFormat::Doc | FileFormat::Ppt | FileFormat::Xls | FileFormat::Xlsx
            ))
}

pub(super) fn unavailable(key: &str) -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "writing this equation property needs the equation feature",
    )
    .with_property_wire(key)
    .with_suggestion("build litchi-cli with --features equation")
}

/// Skip all format-specific staging when this build has no equation writer.
#[cfg(any(feature = "xls", feature = "xlsx", feature = "ppt", feature = "doc"))]
pub(super) fn disabled(props: &Props<'_>) -> Error {
    match props.iter().next() {
        Some((key, _)) => unavailable(key.as_str()),
        None => Error::new(Code::MissingProperty, "an equation needs a source")
            .with_property_wire("latex"),
    }
}

/// Project the wired verbs once, when constructing the format's static table.
/// The positions still match the indexes used by its read adapter.
pub(super) const fn projection<const N: usize>(
    format: FileFormat,
    properties: &[PropSpec],
) -> [PropSpec; N] {
    let mut out = [properties[0]; N];
    let mut i = 0;
    while i < N {
        let mut prop = properties[i];
        if !cfg!(feature = "equation") {
            let key = prop.name.as_bytes();
            let writable = match format {
                FileFormat::Pptx => writes_latex(format) && !matches!(key, b"progId" | b"mtef"),
                FileFormat::Docx => {
                    matches!(key, b"omml" | b"mode")
                        || (matches!(key, b"latex" | b"formula") && writes_latex(format))
                },
                _ => false,
            };
            prop.access.add &= writable;
            prop.access.set &= writable
                || matches!(format, FileFormat::Pptx)
                    && matches!(key, b"x" | b"y" | b"width" | b"height");
            prop.access.get &= match key {
                b"latex" => match format {
                    FileFormat::Doc => {
                        cfg!(feature = "markdown-equations") || cfg!(feature = "conversion")
                    },
                    FileFormat::Pptx => cfg!(feature = "pptx-math"),
                    _ => false,
                },
                b"mtef" | b"error" => matches!(format, FileFormat::Xls | FileFormat::Ppt),
                b"progId" => !matches!(format, FileFormat::Xlsx),
                _ => true,
            };
        }
        out[i] = prop;
        i += 1;
    }
    out
}
