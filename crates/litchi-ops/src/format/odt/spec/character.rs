//! Text properties shared by runs and paragraph styles.
use super::{COLOR, PropSpec, SIGNED, SIZE, ValueType, create};

/// Entries after text and style are also the character block of a paragraph.
pub(crate) static RUN_PROPS: &[PropSpec] = &[
    create("text", ValueType::Text),
    create("style", ValueType::Text),
    create("bold", ValueType::Bool),
    create("italic", ValueType::Bool),
    create("underline", ValueType::Bool),
    create("strike", ValueType::Bool),
    create("size", SIZE),
    create("color", COLOR),
    create("font", ValueType::Text),
    create("highlight", COLOR),
    create("superscript", ValueType::Bool),
    create("subscript", ValueType::Bool),
    create("caps", ValueType::Bool),
    create("smallcaps", ValueType::Bool),
    create("font.latin", ValueType::Text),
    create("font.ea", ValueType::Text),
    create("font.cs", ValueType::Text),
    create("bold.cs", ValueType::Bool),
    create("italic.cs", ValueType::Bool),
    create("size.cs", SIZE),
    create("lang.latin", ValueType::Text),
    create("lang.ea", ValueType::Text),
    create("lang.cs", ValueType::Text),
    create("charSpacing", ValueType::Length(SIGNED)),
];
