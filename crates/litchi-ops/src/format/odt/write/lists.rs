//! Decode the entire list request against one original paragraph.
use super::paragraph::matches_any;
use super::{Code, Node, Props, Result, add_int, coerce_text, find_prop, refusal, wrong};
use crate::node::Value;
use litchi_odt::body::Numbering;

pub(in crate::format::odt) fn value(
    (n, id, token): (Numbering, Option<u32>, char),
    index: usize,
) -> Option<Value<'static>> {
    if index == 46 {
        return Some(Value::Text(id?.to_string().into()));
    }
    if index == 45 && id.is_some() && matches!(n, Numbering::Ordered(..)) {
        let mut buf = [0; 4];
        return Some(Value::Text(super::super::parts::num_format(
            if token == '\0' {
                ""
            } else {
                token.encode_utf8(&mut buf)
            },
        )));
    }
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
pub(super) fn request(
    props: &Props<'_>,
    node: Option<&Node<'_>>,
    supplied: &str,
    body: litchi_odt::body::Body<'_>,
    style: &mut Option<u32>,
) -> Result<Option<Numbering>> {
    let unsupported = |name: &str| {
        super::paragraph::unavailable(
            props
                .iter()
                .find(|(k, _)| k.as_str().eq_ignore_ascii_case(name))
                .map_or(supplied, |(k, _)| k.as_str()),
        )
    };
    let leaf = node.and_then(Node::leaf);
    let restricted = || leaf.is_some_and(|p| !p.can_edit_numbering());
    let binding = leaf.and_then(|p| p.list_binding());
    let original = binding.map_or(Numbering::None, |v| v.0);
    let old = binding.and_then(|v| v.1);
    let mut id = if let Some((key, _)) = props
        .iter()
        .find(|(k, _)| k.as_str().eq_ignore_ascii_case("numId"))
    {
        Some(
            add_int(props, "numId")
                .and_then(|n| {
                    n.and_then(|v| u32::try_from(v).ok())
                        .ok_or_else(|| wrong("numId"))
                })
                .map_err(|e| e.with_property_wire(key.as_str()))?,
        )
    } else {
        old
    };
    let (mut bullet, mut level, mut start) = match original {
        Numbering::None => (false, 0, None),
        Numbering::Bullet(level) => (true, level, None),
        Numbering::Ordered(level, start) => (false, level, start),
    };
    let kind = find_prop(props, "listStyle");
    let depth = find_prop(props, "numLevel");
    let first = find_prop(props, "start");
    if depth.is_some() {
        level = match add_int(props, "numLevel")? {
            Some(n @ 0..=8) => n as u8,
            Some(9) => return Err(unsupported("numLevel")),
            None => 0,
            _ => {
                return Err(refusal(Code::InvalidValue, "list levels run from 0 to 8")
                    .with_property_wire("numLevel"));
            },
        };
    }
    if first.is_some() {
        start = match add_int(props, "start")? {
            Some(n @ 0..=32767) => Some(n as u16),
            None => None,
            _ => {
                return Err(
                    refusal(Code::InvalidValue, "list starts run from 0 to 32767")
                        .with_property_wire("start"),
                );
            },
        };
    }
    if let Some(v) = kind {
        let raw = coerce_text(v, "listStyle")?.unwrap_or_else(|| "none".to_owned());
        let name = raw.trim();
        if matches_any(name, "none clear remove") {
            if find_prop(props, "numId").is_some() {
                return Err(unsupported("numId"));
            }
            if depth.is_some() || first.is_some() {
                return Err(unsupported(if first.is_some() {
                    "start"
                } else {
                    "numLevel"
                }));
            }
            if restricted() {
                return Err(unsupported(supplied));
            }
            return Ok(leaf
                .is_some_and(|p| p.is_numbered())
                .then_some(Numbering::None));
        }
        bullet = matches_any(name, "bullet ul unordered");
        if !bullet && !matches_any(name, "ordered ol numbered decimal") {
            return Err(
                if !matches_any(
                    name,
                    "upperLetter lowerLetter roman lowerRoman upperRoman alpha lowerAlpha upperAlpha upperLatin lowerLatin decimalZero ordinal cardinalText ordinalText hex chicago",
                ) {
                    wrong("listStyle")
                } else {
                    unsupported("listStyle")
                },
            );
        }
    }
    // A generic kind or depth edit may leave an inherited definition.
    // A supplied id must support the requested level.
    if let Some(index) = id {
        let pinned = find_prop(props, "numId").is_some();
        let target = body.explicit_list(index, level);
        if !pinned
            && (kind.is_some() || depth.is_some())
            && (leaf.is_some_and(|p| !p.has_list_wrapper())
                || target
                    .as_ref()
                    .is_none_or(|(_, b)| kind.is_some() && bullet != *b))
        {
            id = None;
        } else {
            let (_, is_bullet) = target.ok_or_else(|| {
                unsupported(
                    if depth.is_some() && body.explicit_list(index, 0).is_some() {
                        "numLevel"
                    } else {
                        "numId"
                    },
                )
            })?;
            if kind.is_some() && bullet != is_bullet {
                return Err(unsupported("listStyle"));
            }
            bullet = is_bullet;
        }
    }
    if bullet && first.is_some() {
        return Err(unsupported("start"));
    }
    if id.is_none() && original == Numbering::None && kind.is_none() && start.is_none() {
        return if depth.is_some_and(|v| !v.is_null()) {
            Err(unsupported("numLevel"))
        } else {
            Ok(None)
        };
    }
    let after = if bullet {
        Numbering::Bullet(level)
    } else {
        Numbering::Ordered(level, start)
    };
    if after == original && (id == old || find_prop(props, "numId").is_none()) {
        return Ok(None);
    }
    if restricted() {
        return Err(unsupported(supplied));
    }
    *style = id;
    Ok(Some(after))
}
