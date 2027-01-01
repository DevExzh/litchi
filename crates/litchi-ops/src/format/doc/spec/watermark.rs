//! Properties of the document watermark, shared by every stored header copy.
use super::{ColorContext, ElementSpec, Kind, PropSpec, READ_SET_ADD, ValueType, element, prop};

pub(crate) static PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_SET_ADD),
    prop("color", ValueType::Color(ColorContext::Word), READ_SET_ADD),
    prop("font", ValueType::Text, READ_SET_ADD),
    prop("rotation", ValueType::Number, READ_SET_ADD),
    prop("opacity", ValueType::Text, READ_SET_ADD),
    prop("size", ValueType::Text, READ_SET_ADD),
    prop("width", ValueType::Text, READ_SET_ADD),
    prop("height", ValueType::Text, READ_SET_ADD),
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
