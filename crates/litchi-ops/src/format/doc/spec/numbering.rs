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

macro_rules! numbering_props {
    ($($level:literal)*) => {
        // Both elements accept the keys of the levels. One table holds the
        // keys only a definition has, the shared ones and those only an
        // instance has, so that each element takes its part of it.
        static NUMBERING_KEYS: &[PropSpec] = &[
            ID,
            prop("type", ValueType::Token(&MULTI_LEVEL_TYPE), READ_SET_ADD),
            prop("name", ValueType::Text, READ_SET_ADD),
            seed("format", ValueType::Text),
            seed("text", ValueType::Text),
            seed("start", ValueType::Int),
            seed("indent", ValueType::Int),
            $(
                seed(concat!("level", $level, ".format"), ValueType::Text),
                seed(concat!("level", $level, ".text"), ValueType::Text),
                seed(concat!("level", $level, ".start"), ValueType::Int),
                seed(concat!("level", $level, ".indent"), ValueType::Int),
                seed(concat!("level", $level, ".hanging"), ValueType::Int),
                seed(concat!("level", $level, ".justification"), ValueType::Token(&LEVEL_JUSTIFICATION)),
                seed(concat!("level", $level, ".suff"), ValueType::Token(&LEVEL_SUFFIX)),
                seed(concat!("level", $level, ".font"), ValueType::Text),
                seed(concat!("level", $level, ".size"), ValueType::Length(LengthSpec::FONT_SIZE)),
                seed(concat!("level", $level, ".color"), ValueType::Color(ColorContext::Word)),
                seed(concat!("level", $level, ".bold"), ValueType::Bool),
                seed(concat!("level", $level, ".italic"), ValueType::Bool),
            )*
            seed("type", ValueType::Token(&MULTI_LEVEL_TYPE)),
            seed("name", ValueType::Text),
            seed("continue", ValueType::Bool),
            ID,
            prop("abstractNumId", ValueType::Int, READ_SET_ADD),
            $(prop(concat!("startOverride.", $level), ValueType::Int, READ_ADD),)*
        ];
    };
}
numbering_props!(0 1 2 3 4 5 6 7 8);

/// The number of keys that only a definition has.
const DEFINITION_KEYS: usize = 3;
/// The number of readable keys of an instance, which are its last ones.
const INSTANCE_KEYS: usize = 11;
const INSTANCE_START: usize = NUMBERING_KEYS.len() - INSTANCE_KEYS;

/// A list definition (`LSTF`). Its `id` is the native index, a raw
/// identity. The other keys describe the levels of a new definition.
pub(crate) static ABSTRACT_NUM_PROPS: &[PropSpec] = NUMBERING_KEYS.split_at(INSTANCE_START - 3).0;

/// The keys of a definition that `get` reads.
pub(crate) static ABSTRACT_NUM_READ: &[PropSpec] = NUMBERING_KEYS.split_at(DEFINITION_KEYS).0;

/// A list instance (`LFO`): the definition it uses and its start overrides.
/// A new instance can also describe a definition of its own.
pub(crate) static NUM_PROPS: &[PropSpec] = NUMBERING_KEYS.split_at(DEFINITION_KEYS).1;

/// The keys of an instance that `get` reads.
pub(crate) static NUM_READ: &[PropSpec] = NUMBERING_KEYS.split_at(INSTANCE_START).1;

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
