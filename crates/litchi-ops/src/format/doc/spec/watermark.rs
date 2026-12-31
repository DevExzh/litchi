//! Properties of the document watermark, shared by every stored header copy.
use super::{ColorContext, ElementSpec, Kind, PropSpec, READ_SET, ValueType, element, prop};

pub(crate) static PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_SET),
    prop("color", ValueType::Color(ColorContext::Word), READ_SET),
    prop("font", ValueType::Text, READ_SET),
    prop("rotation", ValueType::Number, READ_SET),
    prop("opacity", ValueType::Text, READ_SET),
    prop("size", ValueType::Text, READ_SET),
    prop("width", ValueType::Text, READ_SET),
    prop("height", ValueType::Text, READ_SET),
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
