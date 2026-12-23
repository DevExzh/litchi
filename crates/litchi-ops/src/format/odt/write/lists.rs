//! Decode the entire list request against one original paragraph.
use super::{
    Code, Coerced, Node, Props, Result, ValueType, coerce, coerce_text, find_prop, refusal, wrong,
};
use crate::node::Value;
use litchi_odt::body::Numbering;

pub(in crate::format::odt) fn value(n: Numbering, index: usize) -> Option<Value<'static>> {
    let (kind, fmt, level, start) = match n {
        Numbering::Bullet(level) => ("bullet", "bullet", level, None),
        Numbering::Ordered(level, start) => ("ordered", "decimal", level, start),
        Numbering::None => return None,
    };
    match index {
        42 => Some(Value::Token(kind)),
        43 => Some(Value::Text(level.to_string().into())),
        44 => start.map(|n| Value::Int(n.into())),
        _ => Some(Value::Token(fmt)),
    }
}

#[inline(never)]
pub(super) fn request(props: &Props<'_>, node: Option<&Node<'_>>) -> Result<Option<Numbering>> {
    let original = node
        .and_then(Node::leaf)
        .and_then(|p| p.numbering())
        .unwrap_or(Numbering::None);
    let (mut bullet, mut level, mut start) = match original {
        Numbering::None => (false, 0, None),
        Numbering::Bullet(level) => (true, level, None),
        Numbering::Ordered(level, start) => (false, level, start),
    };
    let kind = find_prop(props, "listStyle");
    let depth = find_prop(props, "numLevel");
    let first = find_prop(props, "start");
    if let Some(v) = kind {
        let raw = coerce_text(v, "listStyle")?.unwrap_or_else(|| "none".to_owned());
        match raw.trim().to_ascii_lowercase().as_str() {
            "none" | "clear" | "remove" => {
                if depth.is_some() || first.is_some() {
                    return Err(wrong("listStyle"));
                }
                return Ok(node
                    .and_then(Node::leaf)
                    .is_some_and(|p| p.is_numbered())
                    .then_some(Numbering::None));
            },
            "bullet" | "ul" | "unordered" => bullet = true,
            "ordered" | "ol" | "numbered" | "decimal" => bullet = false,
            _ => return Err(wrong("listStyle")),
        }
    }
    if let Some(v) = depth {
        level = match coerce(v, ValueType::Int, "numLevel")? {
            Some(Coerced::Int(n @ 0..=8)) => n as u8,
            None => 0,
            _ => {
                return Err(refusal(Code::OutOfRange, "list levels run from 0 to 8")
                    .with_property_wire("numLevel"));
            },
        };
    }
    if let Some(v) = first {
        if bullet {
            return Err(wrong("start"));
        }
        start = match coerce(v, ValueType::Int, "start")? {
            Some(Coerced::Int(n @ 0..=32767)) => Some(n as u16),
            None => None,
            _ => {
                return Err(refusal(Code::OutOfRange, "list starts run from 0 to 32767")
                    .with_property_wire("start"));
            },
        };
    }
    if original == Numbering::None && kind.is_none() && start.is_none() {
        return if depth.is_some_and(|v| !v.is_null()) {
            Err(wrong("numLevel"))
        } else {
            Ok(None)
        };
    }
    let after = if bullet {
        Numbering::Bullet(level)
    } else {
        Numbering::Ordered(level, start)
    };
    Ok((after != original).then_some(after))
}
