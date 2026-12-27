use super::*;

/// A section's page setup, under OfficeCLI's section keys.
pub(crate) static SECTION_PROPS: &[PropSpec] = &[
    prop("type", ValueType::Token(&SECTION_TYPE), READ_SET_ADD),
    prop("pageWidth", ValueType::Length(EXTENT), READ_SET_ADD),
    prop("pageHeight", ValueType::Length(EXTENT), READ_SET_ADD),
    prop("orientation", ValueType::Token(&ORIENTATION), READ_SET_ADD),
    prop("marginTop", ValueType::Length(SIGNED_POINTS), READ_SET_ADD),
    prop(
        "marginBottom",
        ValueType::Length(SIGNED_POINTS),
        READ_SET_ADD,
    ),
    prop("marginLeft", ValueType::Length(EXTENT), READ_SET_ADD),
    prop("marginRight", ValueType::Length(EXTENT), READ_SET_ADD),
    prop("marginHeader", ValueType::Length(EXTENT), READ_SET_ADD),
    prop("marginFooter", ValueType::Length(EXTENT), READ_SET_ADD),
    prop("marginGutter", ValueType::Length(EXTENT), READ_SET_ADD),
    prop("columns", ValueType::Int, READ_SET_ADD),
    prop("columnSpace", ValueType::Length(EXTENT), READ_SET_ADD),
    prop("columns.separator", ValueType::Bool, READ_SET_ADD),
    prop("titlePage", ValueType::Bool, READ_SET_ADD),
    prop("pageNumFmt", ValueType::Token(&PAGE_FORMAT), READ_SET_ADD),
    prop("pageStart", ValueType::Int, READ_SET_ADD),
    prop("lineNumbers", ValueType::Token(&LINE_NUMBERS), READ_SET_ADD),
    prop("lineNumberCountBy", ValueType::Int, READ_SET_ADD),
    prop("lineNumberDistance", ValueType::Int, READ_SET_ADD),
    prop("direction", ValueType::Token(&DIRECTION), READ_SET_ADD),
    prop("rtlGutter", ValueType::Bool, READ_SET_ADD),
    prop("vAlign", ValueType::Token(&SECTION_VALIGN), READ_SET_ADD),
    prop("pgBorders", ValueType::Token(&PAGE_BORDERS), SET_ADD_ONLY),
    prop("pgBorders.top", ValueType::Text, READ_SET_ADD),
    prop("pgBorders.left", ValueType::Text, READ_SET_ADD),
    prop("pgBorders.bottom", ValueType::Text, READ_SET_ADD),
    prop("pgBorders.right", ValueType::Text, READ_SET_ADD),
    prop(
        "pgBorders.offsetFrom",
        ValueType::Token(&BORDER_OFFSET),
        READ_SET_ADD,
    ),
    prop(
        "pgBorders.zOrder",
        ValueType::Token(&BORDER_ORDER),
        READ_SET_ADD,
    ),
    prop(
        "pgBorders.display",
        ValueType::Token(&BORDER_DISPLAY),
        READ_SET_ADD,
    ),
    prop("paperSrc.first", ValueType::Int, READ_SET_ADD),
    prop("paperSrc.other", ValueType::Int, READ_SET_ADD),
    prop("textDirection", ValueType::Token(&FLOW), READ_SET_ADD),
    prop("formProt", ValueType::Bool, READ_SET_ADD),
    prop(
        "footnotePr.numFmt",
        ValueType::Token(&NOTE_FORMAT),
        READ_SET_ADD,
    ),
    prop(
        "footnotePr.numRestart",
        ValueType::Token(&NOTE_RESTART),
        READ_SET_ADD,
    ),
    prop("footnotePr.pos", ValueType::Token(&FOOT_POS), READ_SET_ADD),
    prop(
        "endnotePr.numFmt",
        ValueType::Token(&NOTE_FORMAT),
        READ_SET_ADD,
    ),
    prop(
        "endnotePr.numRestart",
        ValueType::Token(&END_RESTART),
        READ_SET_ADD,
    ),
    prop("footnotePr.numStart", ValueType::Int, READ_SET_ADD),
    prop("endnotePr.numStart", ValueType::Int, READ_SET_ADD),
    prop(
        "endnotePr.pos",
        ValueType::Token(&END_POSITION),
        READ_SET_ADD,
    ),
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

static PAGE_FORMAT: Tokens = Tokens::new(
    "page format",
    NOTE_FORMAT.values(),
    &[("japanesedigitalten", 17)],
);
