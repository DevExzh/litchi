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
    prop("lineNumbers", ValueType::Token(&LINE_NUMBERS), READ_SET),
    prop("lineNumberCountBy", ValueType::Int, READ_SET),
    prop("lineNumberDistance", ValueType::Int, READ_SET),
    prop("direction", ValueType::Token(&DIRECTION), READ_SET),
    prop("rtlGutter", ValueType::Bool, READ_SET),
    prop("vAlign", ValueType::Token(&SECTION_VALIGN), READ_SET),
    prop("pgBorders", ValueType::Token(&PAGE_BORDERS), SET_ONLY),
    prop("pgBorders.top", ValueType::Text, READ_SET),
    prop("pgBorders.left", ValueType::Text, READ_SET),
    prop("pgBorders.bottom", ValueType::Text, READ_SET),
    prop("pgBorders.right", ValueType::Text, READ_SET),
    prop(
        "pgBorders.offsetFrom",
        ValueType::Token(&BORDER_OFFSET),
        READ_SET,
    ),
    prop(
        "pgBorders.zOrder",
        ValueType::Token(&BORDER_ORDER),
        READ_SET,
    ),
    prop(
        "pgBorders.display",
        ValueType::Token(&BORDER_DISPLAY),
        READ_SET,
    ),
    prop("paperSrc.first", ValueType::Int, READ_SET),
    prop("paperSrc.other", ValueType::Int, READ_SET),
    prop("textDirection", ValueType::Token(&FLOW), READ_SET),
    prop("formProt", ValueType::Bool, READ_SET),
    prop(
        "footnotePr.numFmt",
        ValueType::Token(&NOTE_FORMAT),
        READ_SET,
    ),
    prop(
        "footnotePr.numRestart",
        ValueType::Token(&NOTE_RESTART),
        READ_SET,
    ),
    prop("footnotePr.pos", ValueType::Token(&FOOT_POS), READ_SET),
    prop("endnotePr.numFmt", ValueType::Token(&NOTE_FORMAT), READ_SET),
    prop(
        "endnotePr.numRestart",
        ValueType::Token(&END_RESTART),
        READ_SET,
    ),
    prop("footnotePr.numStart", ValueType::Int, READ_SET),
    prop("endnotePr.numStart", ValueType::Int, READ_SET),
    prop("endnotePr.pos", ValueType::Token(&END_POSITION), READ_SET),
    read("columns.equalWidth", ValueType::Bool),
    read("colSpaces", ValueType::Text),
];

use crate::format::word::{
    BORDER_DISPLAY, BORDER_OFFSET, BORDER_ORDER, BORDERS, END_POSITION, NOTE_RESTART,
};
static PAGE_BORDERS: Tokens = Tokens::new(BORDERS.name(), BORDERS.values(), &[("all", 0)]);
static FLOW: Tokens = Tokens::new(
    "text direction",
    &["lrTb", "tbRl", "btLr"],
    &[("lr", 2), ("rl", 1), ("tb", 0)],
);
static END_RESTART: Tokens = Tokens::new("note restart", &["continuous", "eachSect"], &[]);
static FOOT_POS: Tokens = Tokens::new("foot position", &["pageBottom", "beneath"], &[]);

// The last four entries have no corresponding binary Word number format.
static NOTE_FORMAT: Tokens = Tokens::new(
    "note format",
    crate::format::word::NUMBER_FORMATS.split_at(60).0,
    &[],
);
