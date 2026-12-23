//! Text properties shared by runs and paragraph styles.
use super::{COLOR, PropSpec, SIZE, ValueType, create};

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
];
