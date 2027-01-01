//! Excel chart values shared by standalone and embedded workbooks.

use crate::node::Value;
use litchi_xls::chart::{self, CacheKind, GroupKind, SeriesDetails};

pub(super) fn scale(
    axis: Option<&chart::Axis>,
    settings: Option<&chart::AxisSettings>,
) -> [Option<Value<'static>>; 4] {
    let Some(s) = axis.and_then(|a| a.scale.as_ref()) else {
        return [const { None }; 4];
    };
    let field = |mask: u16, value| {
        if s.flags & mask == 0 {
            Value::number(value)
        } else {
            None
        }
    };
    let [min, max] = settings.map(|s| s.bounds).unwrap_or_default();
    [
        min.and_then(Value::number),
        max.and_then(Value::number),
        field(4, s.major),
        field(8, s.minor),
    ]
}

pub(super) fn family(c: &litchi_xls::builder::Chart) -> Option<&'static str> {
    match (c.kind(), c.groups.first().map(|group| &group.kind)) {
        (chart::Kind::Empty, _) => None,
        (chart::Kind::Line, _) => Some("line"),
        (chart::Kind::Bar, Some(GroupKind::Bar { flags, .. })) if flags & 1 == 0 => Some("column"),
        (chart::Kind::Bar, _) => Some("bar"),
        (chart::Kind::Area, _) => Some("area"),
        (chart::Kind::Pie, Some(GroupKind::Pie { hole_size, .. })) if *hole_size != 0 => {
            Some("doughnut")
        },
        (chart::Kind::Pie, _) => Some("pie"),
        (chart::Kind::OfPie, _) => Some("ofPie"),
        (chart::Kind::Scatter, Some(GroupKind::Scatter { flags, .. })) if flags & 1 != 0 => {
            Some("bubble")
        },
        (chart::Kind::Scatter, _) => Some("scatter"),
        (chart::Kind::Radar, _) => Some("radar"),
        (chart::Kind::Surface, _) => Some("surface"),
        (chart::Kind::Stock, _) => Some("stock"),
        (chart::Kind::Combo, _) => Some("combo"),
    }
}

pub(super) fn name(s: &chart::Series, d: &SeriesDetails) -> Option<String> {
    s.name.clone().or_else(|| match d.linked[0].first()? {
        chart::Value::Text(v) => Some(v.clone()),
        chart::Value::Number(n) => Some(n.to_string()),
        _ => None,
    })
}

pub(super) fn points(d: &SeriesDetails, kind: CacheKind) -> Option<Value<'static>> {
    let linked = &d.linked[kind as usize];
    if linked.is_empty() {
        return None;
    }
    let mut text = String::new();
    for (i, v) in linked.iter().enumerate() {
        if i != 0 {
            text.push(',');
        }
        match v {
            chart::Value::Number(n) => text.push_str(&n.to_string()),
            chart::Value::Text(t) => text.push_str(t),
            chart::Value::Blank => (),
        }
    }
    Some(Value::from(text))
}
