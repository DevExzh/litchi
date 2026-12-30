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
        2 => {
            let limits = &litchi_equation::Limits::DEFAULT;
            let omml = file.equation_omml(index, limits.max_input_bytes())?;
            let latex = litchi_equation::omml_to_latex(&omml, limits).ok()?;
            Some(Value::Text(latex.into()))
        },
        _ => None,
    }
}
