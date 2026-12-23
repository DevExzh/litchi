//! DOCX-compatible positions in twips with optional alignment and leader.
use super::{OdfLength, PropValue, Props, Result, tab_props, wrong};
use crate::Key;
use crate::format::odt::parts::{tab_kind, tab_leader, twips};
use crate::node::Value;
use litchi_odf_common::value::LengthUnit;
use litchi_odt::body::{TabStopSpec, parts::TabStop};

pub(in crate::format::odt) fn value(stops: Vec<TabStop<'_>>) -> Option<Value<'static>> {
    if stops.len() > 256 {
        return None;
    }
    let mut items = Vec::with_capacity(stops.len());
    let mut previous = -1;
    for stop in stops {
        let pos = twips(stop.position())?;
        let kind = tab_kind(&stop);
        let leader = tab_leader(&stop);
        if pos <= previous || pos > 31680 {
            return None;
        }
        previous = pos;
        items.push(if leader != "none" {
            format!("{pos}:{kind}:{leader}")
        } else if kind == "left" {
            pos.to_string()
        } else {
            format!("{pos}:{kind}")
        });
    }
    Some(Value::from(items))
}

#[inline(never)]
pub(super) fn parse(value: &PropValue<'_>, name: &str) -> Result<Vec<TabStopSpec>> {
    let bad = || wrong("tabs");
    let mut stops = Vec::new();
    let mut push = |raw: &str| {
        let mut parts = raw.trim().split(':');
        let pos = parts.next().ok_or_else(bad)?;
        match pos.parse::<i32>() {
            Ok(-31680..=-1) => return Err(super::paragraph::unavailable(name)),
            Ok(0..=31680) => {},
            _ => return Err(bad()),
        }
        let mut props = Props::new().with(Key::wire("pos"), pos);
        if let Some(kind) = parts.next() {
            props.push(
                Key::wire("val"),
                match kind {
                    "start" => "left",
                    "end" => "right",
                    "left" | "center" | "right" | "decimal" => kind,
                    "bar" | "num" | "clear" => return Err(super::paragraph::unavailable(name)),
                    _ => return Err(bad()),
                },
            );
        }
        if let Some(leader) = parts.next() {
            if leader == "heavy" {
                return Err(super::paragraph::unavailable(name));
            }
            props.push(Key::wire("leader"), leader);
        }
        if parts.next().is_some() || stops.len() == 256 {
            return Err(bad());
        }
        let mut stop = (
            None,
            TabStopSpec::new(OdfLength::new(0.0, LengthUnit::Point)),
        );
        tab_props(&props, &mut stop, true).map_err(|_| bad())?;
        stops.push(stop);
        Ok(())
    };
    match value {
        PropValue::Null => {},
        PropValue::Text(text) if text.is_empty() => {},
        PropValue::Text(text) => text.split(',').try_for_each(&mut push)?,
        PropValue::List(items) => items.iter().try_for_each(|s| push(s))?,
        _ => return Err(bad()),
    }
    sort(&mut stops);
    if stops.windows(2).any(|pair| pair[0].0 == pair[1].0) {
        return Err(bad());
    }
    Ok(stops.into_iter().map(|s| s.1).collect())
}

#[inline(never)]
pub(super) fn sort(stops: &mut super::TabList) {
    stops.sort_by_key(|(position, _)| position.unwrap_or(i64::MAX));
}
