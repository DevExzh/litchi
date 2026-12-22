//! DOCX-compatible positions in twips with optional alignment and leader.
use super::{OdfLength, PropValue, Props, Result, Scalar, ValueType, tab_props, wrong};
use crate::Key;
use crate::format::odt::parts::tab_value;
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
        let (Value::Int(pos), Value::Token(kind), Value::Token(leader)) = (
            tab_value(&stop, 0)?,
            tab_value(&stop, 1)?,
            tab_value(&stop, 2)?,
        ) else {
            return None;
        };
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

pub(super) fn parse(value: &PropValue<'_>) -> Result<Vec<TabStopSpec>> {
    let bad = || wrong("tabs");
    let mut stops = Vec::new();
    let mut push = |raw: &str| {
        let mut parts = raw.trim().split(':');
        let mut props = Props::new().with(Key::wire("pos"), parts.next().ok_or_else(bad)?);
        if let Some(kind) = parts.next() {
            props.push(
                Key::wire("val"),
                match kind {
                    "start" => "left",
                    "end" => "right",
                    "left" | "center" | "right" | "decimal" => kind,
                    _ => return Err(bad()),
                },
            );
        }
        if let Some(leader) = parts.next() {
            props.push(Key::wire("leader"), leader);
        }
        if parts.next().is_some() || stops.len() == 256 {
            return Err(bad());
        }
        let mut stop = (
            None,
            TabStopSpec::new(OdfLength::new(0.0, LengthUnit::Point)),
        );
        tab_props(&props, &mut stop, true)?;
        stops.push(stop);
        Ok(())
    };
    value.with_coerced(ValueType::List, |v| match v {
        None => Ok(()),
        Some(Scalar::Text(text)) => text.split(',').try_for_each(&mut push),
        Some(Scalar::List(items)) => items.iter().try_for_each(|s| push(s)),
        _ => Err(bad()),
    })?;
    stops.sort_unstable_by_key(|s| s.0);
    if stops.windows(2).any(|pair| pair[0].0 == pair[1].0) {
        return Err(bad());
    }
    Ok(stops.into_iter().map(|s| s.1).collect())
}
