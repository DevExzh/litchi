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
    let bad = || wrong("tabs").with_property_wire(name);
    let mut stops = Vec::new();
    let mut push = |raw: &str| {
        let mut parts = raw.trim().split(':');
        let pos = parts.next().ok_or_else(bad)?;
        let kind = parts.next().unwrap_or("left");
        let leader = parts.next().unwrap_or("none");
        if parts.next().is_some() {
            return Err(bad());
        }
        let pos = pos
            .parse::<i32>()
            .ok()
            .filter(|v| (-31680..=31680).contains(v))
            .ok_or_else(bad)?;
        let mut unsupported = pos < 0 || leader == "heavy";
        let kind = match kind {
            "start" => "left",
            "end" => "right",
            "bar" | "num" | "clear" => {
                unsupported = true;
                "left"
            },
            _ => kind,
        };
        let props = Props::from_wire([
            ("val", kind),
            ("leader", if leader == "heavy" { "none" } else { leader }),
        ])
        .with(Key::wire("pos"), pos.abs());

        let mut stop = (
            None,
            TabStopSpec::new(OdfLength::new(0.0, LengthUnit::Point)),
        );
        tab_props(&props, &mut stop, true).map_err(|_| bad())?;
        if unsupported || stops.len() == 256 {
            return Err(super::paragraph::unavailable(name));
        }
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
    litchi_core::sort::by_key(stops, |(position, _)| position.unwrap_or(i64::MAX));
}
