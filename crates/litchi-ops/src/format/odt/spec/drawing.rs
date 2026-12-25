//! A picture and a text box share the same frame properties. Keep the
//! content keys at opposite ends so the registry can borrow both slices.
use super::{LengthSpec, PropSpec, ValueType, create};

pub(crate) static PICTURE_PROPS: &[PropSpec] = FRAME.split_at(14).0;
pub(crate) static TEXT_BOX_PROPS: &[PropSpec] = FRAME.split_at(1).1;

static FRAME: [PropSpec; 15] = [
    create("src", ValueType::Text),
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
    create("text", ValueType::Text),
];
