//! The `level<N>.*` keys of a new list definition or instance, which DOCX
//! and DOC share. Both elements accept all of them, for levels 0 to 8, after
//! the keys of their own.

use crate::node::spec::{Access, PropSpec};
use crate::registry::{Admission, Constraint};
use crate::value::{ColorContext, LengthSpec, Tokens, ValueType};

/// A level's `justification`: `ST_Jc` as levels use it.
pub(crate) static LEVEL_JUSTIFICATION: Tokens = Tokens::new(
    "level justification",
    &["left", "center", "right", "start", "end"],
    &[],
);

/// A level's `suff`: `ST_LevelSuffix`.
pub(crate) static LEVEL_SUFFIX: Tokens =
    Tokens::new("level suffix", &["tab", "space", "nothing"], &[("none", 2)]);

/// A definition's `type`: `ST_MultiLevelType`.
pub(crate) static MULTI_LEVEL_TYPE: Tokens = Tokens::new(
    "multi-level type",
    &["hybridMultilevel", "multilevel", "singleLevel"],
    &[("hybrid", 0), ("multi", 1), ("single", 2)],
);

/// The domain of `start`.
pub(crate) const START: Constraint = Constraint::Int {
    min: 0,
    max: 32_767,
};
/// The domain of `indent`, in twips.
pub(crate) const INDENT: Constraint = Constraint::Int {
    min: -31_680,
    max: 31_680,
};
/// The domain of `hanging`, in twips.
pub(crate) const HANGING: Constraint = Constraint::Int {
    min: 0,
    max: 31_680,
};

const fn seed(name: &'static str, ty: ValueType, constraint: Constraint) -> PropSpec {
    PropSpec {
        access: Access {
            get: false,
            set: false,
            add: true,
        },
        admission: Admission {
            constraint,
            ..Admission::NONE
        },
        ..PropSpec::new(name, ty)
    }
}

macro_rules! level_seeds {
    ($($n:literal)*) => {
        /// The keys, level by level.
        pub(crate) static LEVEL_SEEDS: &[PropSpec] = &[$(
            seed(concat!("level", $n, ".format"), ValueType::Text, Constraint::NotEmpty),
            seed(concat!("level", $n, ".text"), ValueType::Text, Constraint::None),
            seed(concat!("level", $n, ".start"), ValueType::Int, START),
            seed(concat!("level", $n, ".indent"), ValueType::Int, INDENT),
            seed(concat!("level", $n, ".hanging"), ValueType::Int, HANGING),
            seed(concat!("level", $n, ".justification"), ValueType::Token(&LEVEL_JUSTIFICATION), Constraint::None),
            seed(concat!("level", $n, ".suff"), ValueType::Token(&LEVEL_SUFFIX), Constraint::None),
            seed(concat!("level", $n, ".font"), ValueType::Text, Constraint::NotEmpty),
            seed(concat!("level", $n, ".size"), ValueType::Length(LengthSpec::FONT_SIZE), Constraint::None),
            seed(concat!("level", $n, ".color"), ValueType::Color(ColorContext::Word), Constraint::None),
            seed(concat!("level", $n, ".bold"), ValueType::Bool, Constraint::None),
            seed(concat!("level", $n, ".italic"), ValueType::Bool, Constraint::None),
        )*];
    };
}
level_seeds!(0 1 2 3 4 5 6 7 8);

/// The keys that the element `name` takes after its own.
pub(crate) fn seeds(name: &str) -> &'static [PropSpec] {
    match name {
        "abstractNum" | "num" => LEVEL_SEEDS,
        _ => &[],
    }
}
