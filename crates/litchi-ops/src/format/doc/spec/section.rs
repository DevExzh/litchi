use super::*;

/// A section's page setup, under OfficeCLI's section keys.
pub(crate) static SECTION_PROPS: &[PropSpec] = &[
    prop("type", ValueType::Token(&SECTION_TYPE), READ_SET),
    prop("pageWidth", ValueType::Length(EXTENT), READ_SET),
    prop("pageHeight", ValueType::Length(EXTENT), READ_SET),
    prop("orientation", ValueType::Token(&ORIENTATION), READ_SET),
    prop("marginTop", ValueType::Length(SIGNED_POINTS), READ_SET),
    prop("marginBottom", ValueType::Length(SIGNED_POINTS), READ_SET),
    prop("marginLeft", ValueType::Length(EXTENT), READ_SET),
    prop("marginRight", ValueType::Length(EXTENT), READ_SET),
    prop("marginHeader", ValueType::Length(EXTENT), READ_SET),
    prop("marginFooter", ValueType::Length(EXTENT), READ_SET),
    prop("marginGutter", ValueType::Length(EXTENT), READ_SET),
    prop("columns", ValueType::Int, READ_SET),
    prop("columnSpace", ValueType::Length(EXTENT), READ_SET),
    prop("columns.separator", ValueType::Bool, READ_SET),
    prop("titlePage", ValueType::Bool, READ_SET),
    prop("pageNumFmt", ValueType::Text, READ_SET),
    prop("pageStart", ValueType::Int, READ_SET),
    read("lineNumbers", ValueType::Token(&LINE_NUMBERS)),
    read("lineNumberCountBy", ValueType::Int),
    read("lineNumberDistance", ValueType::Int),
    prop("direction", ValueType::Token(&DIRECTION), READ_SET),
    prop("rtlGutter", ValueType::Bool, READ_SET),
    prop("vAlign", ValueType::Token(&SECTION_VALIGN), READ_SET),
];
