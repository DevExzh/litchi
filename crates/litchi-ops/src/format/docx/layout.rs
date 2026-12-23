//! Document page layout writes address the final section, including an
//! implicit one. The root stays readable without opening the main story.

use super::Docx;
use super::section::SECTION_PROPS;
use super::spec::{DOCUMENT_ROOT_PROPS, index_of};
use super::write::Commit;
use crate::node::spec::PropSpec;
use crate::props::Props;
use crate::registry::Operation;
use crate::value::{Tokens, ValueType};
use crate::{Code, Error, Result};

static PRESENT: Tokens = Tokens::new("section properties", &["present"], &[]);

const fn shortcut(name: &str) -> PropSpec {
    let mut spec = SECTION_PROPS[index_of(SECTION_PROPS, name)];
    spec.access.add = false;
    spec.access.get = false;
    spec
}

pub(super) static PROPS: &[PropSpec] = &[
    shortcut("docGrid.type"),
    shortcut("docGrid.linePitch"),
    shortcut("docGrid.charSpace"),
    shortcut("pageWidth"),
    shortcut("pageHeight"),
    shortcut("orientation"),
    shortcut("marginTop"),
    shortcut("marginBottom"),
    shortcut("marginLeft"),
    shortcut("marginRight"),
    shortcut("marginHeader"),
    shortcut("marginFooter"),
    shortcut("marginGutter"),
    shortcut("columns.equalWidth"),
    shortcut("columns.separator"),
    {
        let mut spec = PropSpec::new("sectPr", ValueType::Token(&PRESENT));
        spec.access.get = false;
        spec.access.set = true;
        spec
    },
];

pub(super) fn is_key(key: &str) -> bool {
    DOCUMENT_ROOT_PROPS[DOCUMENT_ROOT_PROPS.len() - PROPS.len()..]
        .iter()
        .any(|p| p.name.eq_ignore_ascii_case(key))
}

impl Docx {
    pub(super) fn set_layout(&self, props: Props<'_>, budget: usize) -> Result<Commit> {
        let mut layout = Props::new();
        let mut marker = false;
        for (key, value) in props {
            let name = key.as_str();
            if (marker && name.eq_ignore_ascii_case("sectPr"))
                || layout
                    .iter()
                    .any(|(k, _)| k.as_str().eq_ignore_ascii_case(name))
            {
                return Err(
                    Error::new(Code::InvalidValue, "repeated page layout property")
                        .with_property_wire(name.to_owned()),
                );
            }
            if name.eq_ignore_ascii_case("sectPr") {
                let token = match &value {
                    crate::props::PropValue::Token(token) => Some(token.as_str()),
                    _ => value.as_text(),
                };
                if token.is_none_or(|v| PRESENT.get(v).is_none()) {
                    return Err(Error::new(Code::InvalidValue, "sectPr requires present")
                        .with_property_wire(name.to_owned()));
                }
                marker = true;
            } else {
                layout.push(key, value);
            }
        }
        let attribute = |error: Error| {
            if error.property_wire().is_none()
                && matches!(
                    error.code(),
                    Code::DocumentProtected | Code::UnsupportedCapability | Code::UnsupportedType
                )
            {
                let first = layout
                    .iter()
                    .next()
                    .map_or("sectPr", |(key, _)| key.as_str());
                error.with_property_wire(first)
            } else {
                error
            }
        };
        let editor = self
            .edit_for_write_with_snapshot_budget(budget)
            .map_err(attribute)?;
        self.change_main(editor, budget, 1, |before, limits, document, _| {
            super::section::rewrite_sections(
                before,
                limits.sections_value(),
                document,
                None,
                &layout,
                Operation::Set,
                budget,
            )
        })
        .map_err(attribute)
    }
}
