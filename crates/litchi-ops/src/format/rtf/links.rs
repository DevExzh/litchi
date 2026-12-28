//! A HYPERLINK instruction and its first displayed run.
use super::{
    Rtf,
    node::paint,
    spec::{READ_ADD, READ_SET_ADD, RUN_PROPS, prop},
};
pub(super) use crate::format::underline::UNDERLINE;
use crate::node::Value;
use crate::node::spec::{Access, PropSpec};
use crate::value::{Length, ValueType};
use litchi_rtf::UnderlineStyle as Line;
use std::borrow::Cow;

// In Word vocabulary order.
pub(super) static LINES: &[Line] = &[
    Line::None,
    Line::Single,
    Line::Words,
    Line::Double,
    Line::Thick,
    Line::Dotted,
    Line::ThickDotted,
    Line::Dashed,
    Line::ThickDashed,
    Line::LongDash,
    Line::ThickLongDash,
    Line::DashDot,
    Line::ThickDashDot,
    Line::DashDotDot,
    Line::ThickDashDotDot,
    Line::Wave,
    Line::HeavyWave,
    Line::DoubleWave,
];

pub(crate) fn get(file: &Rtf, i: usize, index: usize) -> Option<Value<'_>> {
    let package = file.package();
    if index >= 6 {
        let format = package.hyperlink_formats(i).next()?;
        return style(package, &format, index);
    }
    let field = package.fields().get(i)?;
    if index == 0 {
        return Some(Value::Text(Cow::Borrowed(&field.result)));
    }
    let link = field.hyperlink()?;
    let value = match index {
        1 => link.external_target(),
        2 | 5 => link.bookmark(),
        3 => link.screen_tip(),
        4 => link.target_frame(),
        _ => None,
    };
    Some(Value::Text(Cow::Owned(value?.to_owned())))
}

pub(crate) static PROPS: &[PropSpec] = &[
    prop("text", ValueType::Text, READ_SET_ADD),
    prop("url", ValueType::Text, READ_SET_ADD),
    prop("anchor", ValueType::Text, READ_ADD),
    prop("tooltip", ValueType::Text, READ_ADD),
    prop("tgtFrame", ValueType::Text, Access::READ),
    prop("docLocation", ValueType::Text, READ_SET_ADD),
    RUN_PROPS[1],
    RUN_PROPS[2],
    RUN_PROPS[3],
    RUN_PROPS[4],
    RUN_PROPS[5],
    prop("underline", ValueType::Token(&UNDERLINE), READ_SET_ADD),
];

pub(crate) fn style<'a>(
    package: &'a litchi_rtf::Package,
    format: &litchi_rtf::edit::RunFormatPatch,
    index: usize,
) -> Option<Value<'a>> {
    Some(match index {
        6 => Value::Text(Cow::Borrowed(format.font_name(package)?)),
        7 => Value::Length(Length::from_half_points(format.size()?.get().into())),
        8 => Value::Bool(format.bold()?),
        9 => Value::Bool(format.italic()?),
        10 => paint(format.foreground(package)?)?,
        11 => {
            let line = format.underline()?;
            Value::Token(UNDERLINE.values()[LINES.iter().position(|l| *l == line)?])
        },
        _ => return None,
    })
}
