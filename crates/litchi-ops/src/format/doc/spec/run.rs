//! Word underline names and the corresponding binary patterns.

use super::*;
use crate::format::word;
use litchi_doc::parts::chp::UnderlineStyle as U;

static PATTERNS: &[U] = &[
    U::None,
    U::Single,
    U::WordsOnly,
    U::Double,
    U::Thick,
    U::Dotted,
    U::DottedHeavy,
    U::Dashed,
    U::DashedHeavy,
    U::DashLong,
    U::DashLongHeavy,
    U::DashDot,
    U::DashDotHeavy,
    U::DashDotDot,
    U::DashDotDotHeavy,
    U::Wavy,
    U::WavyHeavy,
    U::WavyDouble,
];

pub(crate) fn underline_style(name: &str) -> Option<U> {
    let i = UNDERLINE.values().iter().position(|&s| s == name)?;
    PATTERNS.get(i).copied()
}

pub(crate) fn underline_name(style: U) -> &'static str {
    let i = PATTERNS
        .iter()
        .position(|&v| v == style)
        .expect("every Kul has a Word token");
    UNDERLINE.values()[i]
}

/// Run properties, in [`super::super::node::NodeProps`] index order. Values are the
/// reader's resolved run properties (direct formatting over the style chain).
pub(crate) static RUN_PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_SET_ADD),
    prop("font", ValueType::Text, READ_SET_ADD),
    prop(
        "size",
        ValueType::Length(LengthSpec::FONT_SIZE),
        READ_SET_ADD,
    ),
    prop("bold", ValueType::Bool, READ_SET_ADD),
    prop("italic", ValueType::Bool, READ_SET_ADD),
    prop("color", ValueType::Color(ColorContext::Word), READ_SET_ADD),
    prop("underline", ValueType::Token(&UNDERLINE), READ_SET_ADD),
    prop("strike", ValueType::Bool, READ_SET_ADD),
    prop("caps", ValueType::Bool, READ_SET_ADD),
    prop("smallcaps", ValueType::Bool, READ_SET_ADD),
    prop("superscript", ValueType::Bool, READ_SET_ADD),
    prop("subscript", ValueType::Bool, READ_SET_ADD),
    // The run's character style (`sprmCIstd`).
    prop("rStyle", ValueType::Text, READ_SET_ADD),
    prop("highlight", ValueType::Token(&HIGHLIGHT), READ_SET_ADD),
    prop("vanish", ValueType::Bool, READ_SET_ADD),
    prop("hidden", ValueType::Bool, READ_SET_ADD),
    prop("dstrike", ValueType::Bool, READ_SET_ADD),
    prop("outline", ValueType::Bool, READ_SET_ADD),
    prop("shadow", ValueType::Bool, READ_SET_ADD),
    prop("emboss", ValueType::Bool, READ_SET_ADD),
    prop("imprint", ValueType::Bool, READ_SET_ADD),
    prop(
        "charSpacing",
        ValueType::Length(SIGNED_POINTS),
        READ_SET_ADD,
    ),
    prop("vertAlign", ValueType::Token(&VERT_ALIGN), READ_SET_ADD),
    prop("rtl", ValueType::Bool, READ_SET_ADD),
    prop("bold.cs", ValueType::Bool, READ_SET_ADD),
    prop("italic.cs", ValueType::Bool, READ_SET_ADD),
    prop("noproof", ValueType::Bool, READ_SET_ADD),
    prop(
        "size.cs",
        ValueType::Length(LengthSpec::FONT_SIZE),
        READ_SET_ADD,
    ),
    prop("kern", ValueType::Int, READ_SET_ADD),
    prop("position", ValueType::Length(SIGNED_POINTS), READ_SET_ADD),
    prop("font.latin", ValueType::Text, READ_SET_ADD),
    prop("font.ea", ValueType::Text, READ_SET_ADD),
    prop("font.cs", ValueType::Text, READ_SET_ADD),
    prop("direction", ValueType::Token(&DIRECTION), READ_SET_ADD),
    prop("fill", ValueType::Color(ColorContext::Word), READ_SET_ADD),
    prop("shading", ValueType::Text, READ_SET_ADD),
    prop("font.ascii", ValueType::Text, READ_SET_ADD),
    prop("font.hAnsi", ValueType::Text, READ_SET_ADD),
    prop(
        "font.hint",
        ValueType::Token(&word::FONT_HINT),
        READ_SET_ADD,
    ),
    prop(
        "underline.color",
        ValueType::Color(ColorContext::Word),
        READ_SET_ADD,
    ),
    prop("scale", ValueType::Int, READ_SET_ADD),
    prop("lang.latin", ValueType::Text, READ_SET_ADD),
    prop("lang.ea", ValueType::Text, READ_SET_ADD),
    prop("lang.cs", ValueType::Text, READ_SET_ADD),
    prop("em", ValueType::Token(&word::EMPHASIS), READ_SET_ADD),
    prop("snapToGrid", ValueType::Bool, READ_SET_ADD),
    prop("bdr", ValueType::Text, READ_SET_ADD),
    read("shading.val", ValueType::Text),
    read("shading.fill", ValueType::Color(ColorContext::Word)),
    read("shading.color", ValueType::Color(ColorContext::Word)),
    prop("style", ValueType::Text, SET_ADD_ONLY),
];

/// Whether a run property is a character effect.
pub(crate) fn run_effect_key(key: &str) -> bool {
    RUN_PROPS[RUN_SCRIPT..].iter().any(|p| p.name == key)
        || matches!(
            key,
            "rStyle"
                | "strike"
                | "dstrike"
                | "caps"
                | "smallcaps"
                | "vanish"
                | "highlight"
                | "outline"
                | "shadow"
                | "emboss"
                | "imprint"
                | "charSpacing"
                | "vertAlign"
                | "superscript"
                | "subscript"
        )
}
