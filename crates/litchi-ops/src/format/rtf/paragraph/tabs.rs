//! Word tab lists use twips[:alignment[:leader]] for each stop.

use super::super::parts::{tab_leader, tab_val};
use super::{Result, Scalar, Value, invalid};
use litchi_rtf::text::{TabAlignment as A, TabLeader as L, TabStop, TabStops};

pub(super) fn get(tabs: &[TabStop]) -> Option<Value<'static>> {
    if tabs.is_empty() || tabs.iter().any(|t| !(0..=31680).contains(&t.position)) {
        return None;
    }
    Some(Value::from(
        tabs.iter()
            .map(|t| {
                let pos = t.position;
                let align = tab_val(t.alignment);
                if t.leader != L::None {
                    format!("{pos}:{align}:{}", tab_leader(t.leader))
                } else if t.alignment == A::Left {
                    pos.to_string()
                } else {
                    format!("{pos}:{align}")
                }
            })
            .collect::<Vec<_>>(),
    ))
}

pub(super) fn parse(value: Option<Scalar<'_>>) -> Result<Box<TabStops>> {
    let mut tabs = Box::<TabStops>::default();
    let mut push = |s: &str| {
        let mut parts = s.trim().split(':');
        let position = parts
            .next()
            .and_then(|p| p.parse::<i32>().ok())
            .filter(|p| (0..=31680).contains(p))
            .ok_or_else(invalid)?;
        if tabs.iter().any(|t| t.position == position) {
            return Err(invalid());
        }
        let alignment = match parts.next().unwrap_or("start") {
            "start" => A::Left,
            "end" => A::Right,
            name => [A::Left, A::Center, A::Right, A::Decimal, A::Bar]
                .into_iter()
                .find(|&a| tab_val(a) == name)
                .ok_or_else(invalid)?,
        };
        let name = parts.next().unwrap_or("none");
        let leader = [
            L::None,
            L::Dot,
            L::MiddleDot,
            L::Hyphen,
            L::Underscore,
            L::ThickLine,
            L::Equal,
        ]
        .into_iter()
        .find(|&l| tab_leader(l) == name)
        .ok_or_else(invalid)?;
        if parts.next().is_some() {
            return Err(invalid());
        }
        tabs.push(TabStop {
            position,
            alignment,
            leader,
        })
        .map_err(|_| invalid())
    };
    match value {
        None => {},
        Some(Scalar::Text(s)) => s.split(',').try_for_each(push)?,
        Some(Scalar::List(list)) => {
            for s in list {
                push(s)?;
            }
        },
        _ => return Err(invalid()),
    }
    tabs.sort_by_position();
    Ok(tabs)
}
