//! OLE summary properties projected at the document root.
use super::{PropSpec, READ_SET, ValueType, prop, read};

pub(in crate::format::doc) static DOCUMENT_PROPS: &[PropSpec] = &[
    prop("title", ValueType::Text, READ_SET),
    prop("author", ValueType::Text, READ_SET),
    prop("subject", ValueType::Text, READ_SET),
    prop("keywords", ValueType::List, READ_SET),
    prop("description", ValueType::Text, READ_SET),
    prop("lastModifiedBy", ValueType::Text, READ_SET),
    prop("category", ValueType::Text, READ_SET),
    prop("revisionNumber", ValueType::Text, READ_SET),
    prop("created", ValueType::Text, READ_SET),
    prop("modified", ValueType::Text, READ_SET),
    prop("extended.application", ValueType::Text, READ_SET),
    prop("extended.manager", ValueType::Text, READ_SET),
    prop("extended.company", ValueType::Text, READ_SET),
    prop("extended.template", ValueType::Text, READ_SET),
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
];
