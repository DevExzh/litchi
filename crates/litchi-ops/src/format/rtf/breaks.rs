//! Explicit paragraph breaks, in source order.

use super::Rtf;
use crate::{Code, Error, Result, new_node::NewNode};
use litchi_rtf::edit::BreakKind as Kind;

pub(super) const fn name(kind: Kind) -> &'static str {
    match kind {
        Kind::Line => "textWrapping",
        Kind::Page => "page",
        Kind::Column => "column",
    }
}

pub(super) fn parse(node: &NewNode<'_>) -> Result<Kind> {
    let unsupported = |key: &str, message: &'static str| {
        Error::new(Code::UnsupportedProperty, message).with_property_wire(key.to_owned())
    };
    let mut value = None;
    for (key, text) in node.props().iter() {
        let key = key.as_str();
        if !key.eq_ignore_ascii_case("type") && !key.eq_ignore_ascii_case("breakType") {
            return Err(unsupported(key, "an RTF break takes type or breakType"));
        }
        let text = text.as_text().unwrap_or_default();
        let kind = [Kind::Line, Kind::Page, Kind::Column]
            .into_iter()
            .find(|&k| {
                text.eq_ignore_ascii_case(name(k))
                    || k == Kind::Line && text.eq_ignore_ascii_case("line")
            })
            .ok_or_else(|| {
                Error::new(
                    Code::InvalidValue,
                    "a break is page, column, textWrapping or line",
                )
                .with_property_wire(key.to_owned())
            })?;
        if value.replace(kind).is_some() {
            return Err(unsupported(key, "a break type can only be assigned once"));
        }
    }
    Ok(value.unwrap_or_else(|| {
        if node.kind_name().eq_ignore_ascii_case("columnbreak") {
            Kind::Column
        } else if node.kind_name().eq_ignore_ascii_case("linebreak") {
            Kind::Line
        } else {
            Kind::Page
        }
    }))
}

impl Rtf {
    pub(crate) fn breaks(&self) -> &[(usize, Kind)] {
        self.0.breaks.get_or_init(|| Kind::in_body(&self.0.package))
    }
}
