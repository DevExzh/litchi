//! `/numbering`: list definitions, their levels and list instances.
use super::*;

/// `/numbering`: the numbers of list definitions and instances.
pub(crate) const NUMBERING_PROPS: &[PropSpec] = &[
    read("abstractNumCount", ValueType::Int),
    read("numCount", ValueType::Int),
];

const ID: PropSpec = PropSpec {
    access: READ_ADD,
    ..raw("id", ValueType::Int)
};

const fn seed(name: &'static str, ty: ValueType) -> PropSpec {
    prop(name, ty, ADD_ONLY)
}

/// A level's number alignment (`LVLF.jc`).
pub(crate) static LEVEL_JUSTIFICATION: Tokens = Tokens::new(
    "level justification",
    &["left", "center", "right"],
    &[("end", 2), ("start", 0)],
);

/// A list definition (`LSTF`). Its `id` is the native index, a raw
/// identity. The keys after the name describe the levels of a new one, as
/// the shared `level<N>.*` keys do.
pub(crate) const ABSTRACT_NUM_PROPS: &[PropSpec] = &[
    ID,
    prop("type", ValueType::Token(&MULTI_LEVEL_TYPE), READ_SET_ADD),
    prop("name", ValueType::Text, READ_SET_ADD),
    seed("format", ValueType::Text),
    seed("text", ValueType::Text),
    seed("start", ValueType::Int),
    seed("indent", ValueType::Int),
];

/// A list instance (`LFO`): the definition it uses and its start overrides.
/// A new instance can also describe a definition of its own.
pub(crate) const NUM_PROPS: &[PropSpec] = &[
    ID,
    prop("abstractNumId", ValueType::Int, READ_SET_ADD),
    prop("startOverride.0", ValueType::Int, READ_ADD),
    prop("startOverride.1", ValueType::Int, READ_ADD),
    prop("startOverride.2", ValueType::Int, READ_ADD),
    prop("startOverride.3", ValueType::Int, READ_ADD),
    prop("startOverride.4", ValueType::Int, READ_ADD),
    prop("startOverride.5", ValueType::Int, READ_ADD),
    prop("startOverride.6", ValueType::Int, READ_ADD),
    prop("startOverride.7", ValueType::Int, READ_ADD),
    prop("startOverride.8", ValueType::Int, READ_ADD),
    seed("start", ValueType::Int),
    seed("continue", ValueType::Bool),
    seed("type", ValueType::Token(&MULTI_LEVEL_TYPE)),
    seed("name", ValueType::Text),
    seed("format", ValueType::Text),
    seed("text", ValueType::Text),
    seed("indent", ValueType::Int),
];

/// A list level (`LVL`), in the DOCX level order.
pub(crate) static LEVEL_PROPS: &[PropSpec] = &[
    PropSpec {
        access: READ_ADD,
        ..raw("ilvl", ValueType::Int)
    },
    prop("start", ValueType::Int, READ_SET_ADD),
    prop("format", ValueType::Text, READ_SET_ADD),
    prop("lvlText", ValueType::Text, READ_SET_ADD),
    prop(
        "justification",
        ValueType::Token(&LEVEL_JUSTIFICATION),
        READ_SET_ADD,
    ),
    prop("suff", ValueType::Token(&LEVEL_SUFFIX), READ_SET_ADD),
    prop("lvlRestart", ValueType::Int, READ_SET_ADD),
    prop("isLgl", ValueType::Bool, READ_SET_ADD),
    prop("indent", ValueType::Int, READ_SET_ADD),
    prop("hanging", ValueType::Int, READ_SET_ADD),
    prop("font", ValueType::Text, READ_SET_ADD),
    prop(
        "size",
        ValueType::Length(LengthSpec::FONT_SIZE),
        READ_SET_ADD,
    ),
    prop("color", ValueType::Color(ColorContext::Word), READ_SET_ADD),
    prop("bold", ValueType::Bool, READ_SET_ADD),
    prop("italic", ValueType::Bool, READ_SET_ADD),
];
