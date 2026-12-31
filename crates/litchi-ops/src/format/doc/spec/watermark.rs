//! Properties of the document watermark, shared by every stored header copy.
use super::{ColorContext, ElementSpec, Kind, PropSpec, READ_SET, ValueType, element, prop, read};

pub(crate) static PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_SET),
    prop("color", ValueType::Color(ColorContext::Word), READ_SET),
    prop("font", ValueType::Text, READ_SET),
    prop("rotation", ValueType::Number, READ_SET),
    read("opacity", ValueType::Text),
    read("size", ValueType::Text),
    read("width", ValueType::Text),
    read("height", ValueType::Text),
];

pub(super) const ELEMENT: ElementSpec<Kind> = element(
    Kind::Watermark,
    "watermark",
    &["watermark"],
    &[Kind::Document],
    &[],
    &[],
    &["/watermark"],
    PROPS,
);
