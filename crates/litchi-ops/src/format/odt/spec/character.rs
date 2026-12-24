//! Text properties shared by runs and paragraph styles.
use super::{COLOR, PropSpec, SIGNED, SIZE, Tokens, ValueType, create};

static POSITION: Tokens = Tokens::new(
    "vertical alignment",
    &["baseline", "superscript", "subscript"],
    &[("sub", 2), ("super", 1)],
);
static EMPHASIS: Tokens = Tokens::new(
    "emphasis",
    &["none", "dot", "comma", "circle", "underDot"],
    &[],
);

/// First character property after the shared paragraph layout entries.
pub(crate) const PARAGRAPH_CHARACTER: usize = super::PARAGRAPH_PROPS.len() - 18;

/// Runs have three additional properties after the paragraph character block.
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
    create("dstrike", ValueType::Bool),
    create("vanish", ValueType::Bool),
    create("outline", ValueType::Bool),
    create("shadow", ValueType::Bool),
    create("emboss", ValueType::Bool),
    create("imprint", ValueType::Bool),
    create("vertAlign", ValueType::Token(&POSITION)),
    create("underline.color", COLOR),
    create("em", ValueType::Token(&EMPHASIS)),
    create("fill", COLOR),
    create("shading", COLOR),
];
