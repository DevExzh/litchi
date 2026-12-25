//! Fields and tables of contents.

use super::*;

/// Fields in [`super::super::marks::field_value`] index order. `name`, `id`
/// and `format` are operands of the instruction.
pub(crate) const FIELD_PROPS: &[PropSpec] = &[
    prop("fieldType", ValueType::Text, READ_SET_ADD),
    prop("instruction", ValueType::Text, READ_SET_ADD),
    prop("fldLock", ValueType::Bool, READ_ADD),
    read("evaluated", ValueType::Bool),
    prop("name", ValueType::Text, READ_SET_ADD),
    prop("id", ValueType::Text, READ_SET_ADD),
    prop("format", ValueType::Text, READ_SET_ADD),
    prop("text", ValueType::Text, SET_ADD_ONLY),
    prop("hyperlink", ValueType::Bool, SET_ADD_ONLY),
    prop("expression", ValueType::Text, SET_ADD_ONLY),
    prop("trueText", ValueType::Text, SET_ADD_ONLY),
    prop("falseText", ValueType::Text, SET_ADD_ONLY),
    prop("vertAlign", ValueType::Token(&VERT_ALIGN), ADD_ONLY),
    prop("superscript", ValueType::Bool, ADD_ONLY),
    prop("subscript", ValueType::Bool, ADD_ONLY),
];

/// A table of contents, from its `TOC` field's switches.
pub(crate) const TOC_PROPS: &[PropSpec] = &[
    prop("levels", ValueType::Text, READ_SET_ADD),
    prop("hyperlinks", ValueType::Bool, READ_SET_ADD),
    prop("pageNumbers", ValueType::Bool, READ_SET_ADD),
    prop("title", ValueType::Text, ADD_ONLY),
];
