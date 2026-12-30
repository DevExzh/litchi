//! OLE summary properties projected at the document root.
use super::*;

pub(in crate::format::doc) static DOCUMENT_PROPS: &[PropSpec] = &[
    prop("title", ValueType::Text, READ_SET).clearable(),
    prop("author", ValueType::Text, READ_SET).clearable(),
    prop("subject", ValueType::Text, READ_SET).clearable(),
    prop("keywords", ValueType::List, READ_SET).clearable(),
    prop("description", ValueType::Text, READ_SET).clearable(),
    prop("lastModifiedBy", ValueType::Text, READ_SET).clearable(),
    prop("category", ValueType::Text, READ_SET).clearable(),
    prop("revisionNumber", ValueType::Text, READ_SET).clearable(),
    prop("created", ValueType::Text, READ_SET).clearable(),
    prop("modified", ValueType::Text, READ_SET).clearable(),
    prop("extended.application", ValueType::Text, READ_SET).clearable(),
    prop("extended.manager", ValueType::Text, READ_SET).clearable(),
    prop("extended.company", ValueType::Text, READ_SET).clearable(),
    prop("extended.template", ValueType::Text, READ_SET).clearable(),
    read("extended.pages", ValueType::Int),
    read("extended.words", ValueType::Int),
    read("extended.characters", ValueType::Int),
    read("extended.totalTime", ValueType::Int),
    prop("mirrorMargins", ValueType::Bool, READ_SET),
    prop("autoHyphenation", ValueType::Bool, READ_SET),
    prop("evenAndOddHeaders", ValueType::Bool, READ_SET),
    prop("defaultTabStop", ValueType::Text, READ_SET),
    prop(
        "docGrid.type",
        ValueType::Token(&crate::format::word::GRID),
        READ_SET,
    ),
    prop("docGrid.linePitch", ValueType::Int, READ_SET),
    prop("docGrid.charSpace", ValueType::Int, READ_SET),
    prop("docDefaults.font", ValueType::Text, READ_SET),
    prop("docDefaults.font.eastAsia", ValueType::Text, READ_SET),
    prop("docDefaults.font.hAnsi", ValueType::Text, READ_SET),
    prop("docDefaults.font.complexScript", ValueType::Text, READ_SET),
    prop(
        "docDefaults.fontSize",
        ValueType::Length(LengthSpec::FONT_SIZE),
        READ_SET,
    ),
    prop(
        "docDefaults.color",
        ValueType::Color(ColorContext::Word),
        READ_SET,
    ),
    prop("docDefaults.bold", ValueType::Bool, READ_SET),
    prop("docDefaults.italic", ValueType::Bool, READ_SET),
    prop("docDefaults.rtl", ValueType::Bool, READ_SET),
    prop(
        "docDefaults.alignment",
        ValueType::Token(&ALIGNMENT),
        READ_SET,
    ),
    prop(
        "docDefaults.spaceBefore",
        ValueType::Length(SPACING),
        READ_SET,
    ),
    prop(
        "docDefaults.spaceAfter",
        ValueType::Length(SPACING),
        READ_SET,
    ),
    prop("docDefaults.lineSpacing", ValueType::Text, READ_SET),
    shortcut(1),
    shortcut(2),
    shortcut(3),
    shortcut(4),
    shortcut(5),
    shortcut(6),
    shortcut(7),
    shortcut(8),
    shortcut(9),
    shortcut(10),
    prop("trackRevisions", ValueType::Bool, READ_SET),
    prop("gutterAtTop", ValueType::Bool, READ_SET),
    prop("bookFoldPrinting", ValueType::Bool, READ_SET),
    prop("embedFonts", ValueType::Bool, READ_SET),
    prop("embedSystemFonts", ValueType::Bool, READ_SET),
    prop("saveSubsetFonts", ValueType::Bool, READ_SET),
    prop("displayBackgroundShape", ValueType::Bool, READ_SET),
    prop("removePersonalInformation", ValueType::Bool, READ_SET),
    prop("removeDateAndTime", ValueType::Bool, READ_SET),
    prop("printFormsData", ValueType::Bool, READ_SET),
    prop(
        "charSpacingControl",
        ValueType::Token(&COMPRESSION),
        READ_SET,
    ),
    prop("autoSpaceDE", ValueType::Bool, READ_SET),
    prop("autoSpaceDN", ValueType::Bool, READ_SET),
    prop("kinsoku", ValueType::Bool, READ_SET),
    prop("overflowPunct", ValueType::Bool, READ_SET),
    prop("compatibility.mode", ValueType::Text, READ_SET),
    prop("recalcFields", ValueType::Token(&RECALC), SET_ONLY),
];
static RECALC: Tokens = Tokens::new("fields to recalculate", &["seq"], &[]);

static COMPRESSION: Tokens = Tokens::new(
    "character spacing",
    &[
        "doNotCompress",
        "compressPunctuation",
        "compressPunctuationAndJapaneseKana",
    ],
    &[("all", 2), ("none", 0), ("punctuation", 1)],
);

const fn shortcut(index: usize) -> PropSpec {
    let mut spec = SECTION_PROPS[index];
    spec.access = SET_ONLY;
    spec
}
