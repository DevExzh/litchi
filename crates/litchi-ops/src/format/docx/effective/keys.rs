//! Read-only properties, after the fixed positions used by the editors.
use super::super::{
    parts::STYLE_LOCAL,
    spec::{PARAGRAPH_LOCAL, RUN_LOCAL, SPACING},
};
use crate::node::spec::PropSpec;
use crate::value::{ColorContext, LengthSpec, ValueType};

macro_rules! pairs {
    ($($name:literal: $ty:expr),+ $(,)?) => {
        &[$(PropSpec::new(concat!("effective.",$name),$ty),
           PropSpec::new(concat!("effective.",$name,".src"),ValueType::Text)),+]
    };
}

static TEXT: &[PropSpec] = pairs! {
    "size": ValueType::Length(LengthSpec::FONT_SIZE),
    "font.ascii": ValueType::Text,
    "font.eastAsia": ValueType::Text,
    "font.hAnsi": ValueType::Text,
    "font.cs": ValueType::Text,
    "bold": ValueType::Bool,
    "italic": ValueType::Bool,
    "color": ValueType::Color(ColorContext::Word),
    "underline": ValueType::Text,
    "rtl": ValueType::Bool,
};
static STYLE: &[PropSpec] = pairs! {
    "alignment": ValueType::Text,
    "direction": ValueType::Text,
    "highlight": ValueType::Text,
    "lineSpacing": ValueType::Text,
    "spaceBefore": ValueType::Length(SPACING),
    "spaceAfter": ValueType::Length(SPACING),
    "strike": ValueType::Bool,
};

pub(in crate::format::docx) const fn append<const N: usize>(
    base: &[PropSpec],
    extra: &[PropSpec],
) -> [PropSpec; N] {
    let mut table = [base[0]; N];
    let (head, tail) = table.split_at_mut(base.len());
    head.copy_from_slice(base);
    tail.copy_from_slice(extra);
    table
}

pub(in crate::format::docx) static PARAGRAPH: &[PropSpec] =
    &append::<{ PARAGRAPH_LOCAL.len() + TEXT.len() }>(PARAGRAPH_LOCAL, TEXT);
pub(in crate::format::docx) static RUN: &[PropSpec] =
    &append::<{ RUN_LOCAL.len() + TEXT.len() }>(RUN_LOCAL, TEXT);
pub(in crate::format::docx) static STYLES: &[PropSpec] =
    &append::<{ STYLE_LOCAL.len() + STYLE.len() }>(STYLE_LOCAL, STYLE);
