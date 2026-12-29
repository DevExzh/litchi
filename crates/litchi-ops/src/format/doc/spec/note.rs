//! Footnotes and endnotes.

use super::*;

/// Footnote and endnote properties, in [`super::node::NodeProps`] index order.
pub(crate) static NOTE_PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_SET_ADD),
    prop("number", ValueType::Int, Access::READ),
    prop("font", ValueType::Text, READ_SET_ADD),
    prop(
        "size",
        ValueType::Length(LengthSpec::FONT_SIZE),
        READ_SET_ADD,
    ),
    prop("bold", ValueType::Bool, READ_SET_ADD),
    prop("italic", ValueType::Bool, READ_SET_ADD),
    prop("color", ValueType::Color(ColorContext::Word), READ_SET),
    prop("underline", ValueType::Token(&UNDERLINE), SET_ONLY),
    prop("font.latin", ValueType::Text, SET_ADD_ONLY),
    prop("font.ea", ValueType::Text, SET_ADD_ONLY),
    prop("font.cs", ValueType::Text, SET_ADD_ONLY),
    prop("bold.cs", ValueType::Bool, SET_ADD_ONLY),
    prop("italic.cs", ValueType::Bool, SET_ADD_ONLY),
    prop(
        "size.cs",
        ValueType::Length(LengthSpec::FONT_SIZE),
        SET_ADD_ONLY,
    ),
    prop("align", ValueType::Token(&ALIGNMENT), SET_ADD_ONLY),
    prop("direction", ValueType::Token(&DIRECTION), SET_ADD_ONLY),
    prop("referenceDeleted", ValueType::Bool, Access::READ),
];

/// The first property after those of the text runs.
pub(crate) const NOTE_TEXT: usize = NOTE_PROPS.len() - 3;
