//! Native Word math in any RTF story, indexed in source order.
use super::spec::prop;
use crate::node::{
    Value,
    spec::{Access, PropSpec},
};
use crate::value::{Tokens, ValueType};
use litchi_rtf::{MathZoneKind, Package};

static MODE: Tokens = Tokens::new("equation mode", &["display", "inline"], &[]);
pub(super) static PROPS: &[PropSpec] = &[
    prop("mode", ValueType::Token(&MODE), Access::READ),
    prop("error", ValueType::Text, Access::READ),
    #[cfg(feature = "markdown-equations")]
    prop("latex", ValueType::Text, Access::READ),
];

pub(super) fn get(file: &Package, index: usize, property: usize) -> Option<Value<'static>> {
    match property {
        0 => Some(Value::Token(match file.equation(index)?.kind {
            MathZoneKind::Inline => "inline",
            MathZoneKind::Display => "display",
        })),
        1 => file
            .equation(index)
            .is_none()
            .then(|| Value::Text("unrecognized RTF math destination".into())),
        #[cfg(feature = "markdown-equations")]
        2 => latex(file, index).map(|text| Value::Text(text.into())),
        _ => None,
    }
}

impl super::Rtf {
    /// Warn about equations excluded from a plain-text view or a dump.
    #[must_use]
    pub fn equation_warning(&self) -> Option<crate::Error> {
        let (count, first) = self.document().equation_summary()?;
        Some(omitted(count, first))
    }
}

pub(crate) fn omitted(count: usize, first: String) -> crate::Error {
    let suffix = if count == 1 { "" } else { "s" };
    crate::Error::new(
        crate::Code::UnsupportedElement,
        format!("omitted {count} native RTF equation{suffix}, first at {first}"),
    )
}

#[cfg(feature = "markdown-equations")]
pub(crate) fn latex(file: &Package, index: usize) -> Option<String> {
    let limits = &litchi_equation::Limits::DEFAULT;
    let omml = file.equation_omml(index, limits.max_input_bytes())?;
    litchi_equation::omml_to_latex(&omml, limits)
        .ok()
        .filter(|s| !s.is_empty())
}
