//! The picture source or box text followed by the common frame geometry.
use super::{LengthSpec, PropSpec, ValueType, create};

pub(crate) static PICTURE_PROPS: &[PropSpec] = &frame("src");
pub(crate) static TEXT_BOX_PROPS: &[PropSpec] = &frame("text");

const fn frame(content: &'static str) -> [PropSpec; 14] {
    [
        create(content, ValueType::Text),
        create("width", ValueType::Length(LengthSpec::EXTENT)),
        create("height", ValueType::Length(LengthSpec::EXTENT)),
        create("alt", ValueType::Text),
        create("anchor", ValueType::Bool),
        create("wrap", ValueType::Text),
        create("hRelative", ValueType::Text),
        create("vRelative", ValueType::Text),
        create("hAlign", ValueType::Text),
        create("vAlign", ValueType::Text),
        create("hPosition", ValueType::Length(super::SIGNED)),
        create("vPosition", ValueType::Length(super::SIGNED)),
        create("behindText", ValueType::Bool),
        create("relativeHeight", ValueType::Int),
    ]
}
