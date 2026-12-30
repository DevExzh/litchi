//! Property vocabulary for DOC tables, rows and cells.

use super::{
    ADD_ONLY, ColorContext, MERGE, PropSpec, READ_ADD, READ_SET, READ_SET_ADD, SET_ADD_ONLY,
    SET_ONLY, SPACING, Tokens, ValueType, prop, read,
};

static LAYOUT: Tokens = Tokens::new("table layout", &["fixed", "autofit"], &[]);
static TABLE_ALIGNMENT: Tokens = Tokens::new("alignment", &["left", "center", "right"], &[]);
static TABLE_VERTICAL: Tokens = Tokens::new("vertical", &["top", "center", "bottom"], &[]);
static TABLE_FLOW: Tokens = Tokens::new("flow", &["lrTb", "tbRl", "btLr"], &[]);

/// Table properties in node and setter index order.
pub(crate) static TABLE_PROPS: &[PropSpec] = &[
    prop("rows", ValueType::Int, READ_ADD),
    prop("cols", ValueType::Int, READ_ADD),
    prop("width", ValueType::Text, READ_SET_ADD),
    prop("align", ValueType::Token(&TABLE_ALIGNMENT), READ_SET_ADD),
    prop("indent", ValueType::Text, READ_SET_ADD),
    prop("colWidths", ValueType::Text, READ_SET_ADD),
    prop("cellSpacing", ValueType::Int, READ_SET_ADD),
    prop("padding", ValueType::Length(SPACING), SET_ADD_ONLY),
    prop("style", ValueType::Text, SET_ONLY),
    prop("border.all", ValueType::Text, SET_ADD_ONLY),
    prop("border.top", ValueType::Text, SET_ADD_ONLY),
    prop("border.left", ValueType::Text, SET_ADD_ONLY),
    prop("border.bottom", ValueType::Text, SET_ADD_ONLY),
    prop("border.right", ValueType::Text, SET_ADD_ONLY),
    prop("border.horizontal", ValueType::Text, SET_ADD_ONLY),
    prop("border.vertical", ValueType::Text, SET_ADD_ONLY),
    prop("data", ValueType::Text, ADD_ONLY),
    prop("layout", ValueType::Token(&LAYOUT), READ_SET_ADD),
];

static HEIGHT_RULE: Tokens = Tokens::new("height rule", &["auto", "exact", "atLeast"], &[]);

/// Row properties in node and setter index order.
pub(crate) static ROW_PROPS: &[PropSpec] = &[
    prop("header", ValueType::Bool, READ_SET_ADD),
    prop("height", ValueType::Length(SPACING), READ_SET_ADD),
    prop("height.exact", ValueType::Text, SET_ADD_ONLY),
    prop("cantSplit", ValueType::Bool, READ_SET_ADD),
    read("height.rule", ValueType::Token(&HEIGHT_RULE)),
    prop("data", ValueType::Text, ADD_ONLY),
];

pub(crate) static COLUMN_PROPS: &[PropSpec] = &[
    prop("width", ValueType::Text, READ_ADD),
    prop("text", ValueType::Text, ADD_ONLY),
];

pub(super) const COLUMN: super::ElementSpec<super::Kind> = super::element(
    super::Kind::Column,
    "column",
    &["col", "column"],
    &[super::Kind::Table],
    &[],
    &[],
    &["/body/tbl[N]/col[N]"],
    COLUMN_PROPS,
);

/// Cell properties in node and setter index order.
pub(crate) static CELL_PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_ADD),
    prop("fill", ValueType::Color(ColorContext::Word), READ_SET),
    prop("width", ValueType::Text, READ_SET_ADD),
    read("vmerge", ValueType::Token(&MERGE)),
    read("hmerge", ValueType::Token(&MERGE)),
    prop("valign", ValueType::Token(&TABLE_VERTICAL), READ_SET),
    prop("padding.top", ValueType::Int, READ_SET),
    prop("padding.left", ValueType::Int, READ_SET),
    prop("padding.bottom", ValueType::Int, READ_SET),
    prop("padding.right", ValueType::Int, READ_SET),
    prop("nowrap", ValueType::Bool, READ_SET),
    prop("fitText", ValueType::Bool, SET_ONLY),
    prop("tcFitText", ValueType::Bool, READ_SET),
    prop("textDirection", ValueType::Token(&TABLE_FLOW), READ_SET),
    prop("border.all", ValueType::Text, SET_ONLY),
    prop("border.top", ValueType::Text, SET_ONLY),
    prop("border.left", ValueType::Text, SET_ONLY),
    prop("border.bottom", ValueType::Text, SET_ONLY),
    prop("border.right", ValueType::Text, SET_ONLY),
    prop("border.tl2br", ValueType::Text, SET_ONLY),
    prop("border.tr2bl", ValueType::Text, SET_ONLY),
    prop("font", ValueType::Text, READ_SET),
    prop(
        "size",
        ValueType::Length(super::LengthSpec::FONT_SIZE),
        READ_SET,
    ),
    prop("bold", ValueType::Bool, READ_SET),
    prop("italic", ValueType::Bool, READ_SET),
    prop("color", ValueType::Color(ColorContext::Word), READ_SET),
    prop("underline", ValueType::Token(&super::UNDERLINE), READ_SET),
    prop("strike", ValueType::Bool, READ_SET),
    prop("highlight", ValueType::Token(&super::HIGHLIGHT), READ_SET),
];
