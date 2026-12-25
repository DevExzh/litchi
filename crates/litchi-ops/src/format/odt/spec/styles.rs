use super::{HEADING_PROPS, PropSpec, SIGNED, Tokens, ValueType, create, prop, read};

static STYLE_TYPE: Tokens = Tokens::new("style type", &["paragraph", "character"], &[]);
static DIRECTION: Tokens = Tokens::new("direction", &["ltr", "rtl"], &[]);
static POSITION: Tokens = Tokens::new(
    "vertical alignment",
    &["baseline", "superscript", "subscript"],
    &[],
);
pub(super) static UNDERLINE: Tokens = Tokens::new(
    "underline",
    &["none", "single"],
    &[("false", 0), ("true", 1)],
);

pub(crate) static STYLE_PROPS: &[PropSpec] = &{
    let p = HEADING_PROPS;
    [
        create("name", ValueType::Text),
        read("displayName", ValueType::Text),
        read("family", ValueType::Text),
        read("parent", ValueType::Text),
        prop("id", ValueType::Text, true, false, true),
        prop("type", ValueType::Token(&STYLE_TYPE), true, false, true),
        create("basedOn", ValueType::Text),
        create("next", ValueType::Text),
        read("basedOn.path", ValueType::Text),
        p[2],
        p[3],
        p[4],
        p[8],
        p[9],
        p[11],
        p[24],
        p[12],
        p[13],
        create("underline", ValueType::Token(&UNDERLINE)),
        p[15],
        p[16],
        p[17],
        p[18],
        p[19],
        p[22],
        create("smallCaps", ValueType::Bool),
        create("font.latin", ValueType::Text),
        create("font.ea", ValueType::Text),
        create("font.cs", ValueType::Text),
        create("charSpacing", ValueType::Length(SIGNED)),
        create("vertAlign", ValueType::Token(&POSITION)),
        create("outlineLvl", ValueType::Int),
        create("direction", ValueType::Token(&DIRECTION)),
        p[26],
        p[27],
        p[28],
        p[29],
        p[30],
        p[31],
        p[32],
        p[33],
        p[34],
        p[35],
        p[36],
        p[37],
        p[38],
        p[39],
    ]
};
