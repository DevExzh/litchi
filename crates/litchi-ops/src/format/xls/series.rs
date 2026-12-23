//! Workbook series vocabulary, following the XLSX series units.
use super::feature_write::{native, parse_area};
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Constraint, Entry, Operation, Table};
use crate::value::{
    Scalar,
    ValueType::{self, Bool, Int, Number, Text},
};
use crate::{Code, Error, Props, Result};
use litchi_xls::chart::{self, CacheKind, GroupKind, Role, SeriesChange as Change, SeriesDetails};
use litchi_xls::sheet_features::edit::{Edit, Error as Leaf};

const fn settable(name: &'static str, ty: ValueType) -> Entry<()> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::Set(()),
        constraint: Constraint::None,
        clear: false,
    }
}

const fn read(name: &'static str, ty: ValueType) -> Entry<()> {
    Entry::read(PropSpec::new(name, ty))
}

static TABLE: Table<(), 21, 0> = Table::new(
    [
        settable("name", Text),
        settable("values", Text),
        settable("categories", Text),
        settable("color", Text),
        settable("lineWidth", Number),
        settable("lineDash", Text),
        settable("marker", Text),
        settable("markerSize", Int),
        settable("markerColor", Text),
        settable("smooth", Bool),
        settable("invertIfNeg", Bool),
        read("nameRef", Text),
        read("valuesRef", Text),
        read("categoriesRef", Text),
        read("bubbleSize", Text),
        read("bubbleSizeRef", Text),
        read("outlineColor", Text),
        read("secondaryAxis", Bool),
        read("scatterStyle", Text),
        read("trendline.dispEq", Bool),
        read("trendline.dispRSqr", Bool),
    ],
    [],
);
pub(super) static PROPS: &[PropSpec] = &TABLE.readable();

static MARKERS: &[&str] = &[
    "none", "square", "diamond", "triangle", "x", "star", "dot", "dash", "circle", "plus",
];
static DASHES: &[&str] = &["solid", "dash", "dot", "dashDot", "sysDashDotDot"];
static WIDTHS: &[f64] = &[0.25, 1., 2., 3.];

fn rgb(bytes: &[u8]) -> String {
    format!("{:02X}{:02X}{:02X}", bytes[0], bytes[1], bytes[2])
}

pub(super) fn values(
    entry: &chart::Entry,
    index: usize,
    d: &SeriesDetails,
) -> Vec<Option<Value<'static>>> {
    let c = &entry.chart;
    let s = &c.series[index];
    let data = |kind: CacheKind| {
        let mut cells: Vec<_> = c
            .cached_values
            .iter()
            .filter(|v| v.kind == kind && usize::from(v.series) == index)
            .collect();
        cells.sort_by_key(|v| v.point);
        let linked = &d.linked[kind as usize];
        if cells.is_empty() && linked.is_empty() {
            return None;
        }
        let mut text = String::new();
        for (i, v) in cells.iter().map(|v| &v.value).chain(linked).enumerate() {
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
    };
    let group = c
        .groups
        .iter()
        .find(|g| g.order == s.chart_group)
        .map(|g| &g.kind);
    let scatter = matches!(group,Some(GroupKind::Scatter{flags,..}) if flags&1==0);
    let line = scatter
        || matches!(
            group,
            Some(GroupKind::Line { .. } | GroupKind::Radar { filled: false, .. })
        );
    let stroke = d.line.as_ref().filter(|l| l.pattern != 5);
    let marker = d.marker.filter(|_| line);
    let name = s.name.clone().or_else(|| match d.linked[0].first()? {
        chart::Value::Text(v) => Some(v.clone()),
        chart::Value::Number(n) => Some(n.to_string()),
        _ => None,
    });
    let shape = |i: usize, path: &str, attr: &[u8]| {
        crate::format::chart_attr::get(d.shapes[i].as_ref()?.stream(), path, attr)
    };
    let color = |i, path| {
        shape(i, path, b"val")
            .filter(|v| v.len() == 6 && v.bytes().all(|b| b.is_ascii_hexdigit()))
            .map(|v| v.to_ascii_uppercase())
    };
    let outline = stroke.map(|l| color(0, "ln solidFill srgbClr").unwrap_or_else(|| rgb(&l.color)));
    let fill = if line {
        outline.clone()
    } else {
        color(0, "solidFill srgbClr")
            .or_else(|| d.fill.map(|v| rgb(&v)))
            .or_else(|| {
                d.area
                    .as_ref()
                    .filter(|a| a.pattern != 0)
                    .map(|a| rgb(&a.foreground))
            })
    };
    let width = shape(0, "ln", b"w")
        .and_then(|s| s.parse::<u32>().ok())
        .map(|n| f64::from(n) / 12700.)
        .or_else(|| {
            WIDTHS
                .get(usize::try_from(i32::from(stroke?.weight) + 1).ok()?)
                .copied()
        });
    let dash = shape(0, "ln prstDash", b"val")
        .or_else(|| Some(DASHES.get(stroke?.pattern as usize)?.to_string()));
    let points = marker.is_some_and(|m| m.0 != 0);
    let style = match (stroke.is_some(), points, d.smooth) {
        (false, true, _) => "marker",
        (false, false, _) => "none",
        (true, true, true) => "smoothMarker",
        (true, false, true) => "smooth",
        (true, true, false) => "lineMarker",
        _ => "line",
    };
    let reference = |k: usize| d.references[k].clone().map(Value::from);
    vec![
        name.map(Value::from),
        data(CacheKind::Values),
        data(CacheKind::Categories),
        fill.map(Value::from),
        width.and_then(Value::number),
        dash.map(Value::from),
        marker
            .and_then(|m| MARKERS.get(m.0 as usize).copied())
            .map(Value::from),
        marker.map(|m| Value::from(m.1 / 20)),
        marker.map(|m| {
            Value::from(format!(
                "#{}",
                color(1, "solidFill srgbClr").unwrap_or_else(|| rgb(&m.2))
            ))
        }),
        line.then_some(Value::Bool(d.smooth)),
        matches!(group, Some(GroupKind::Bar { .. })).then_some(Value::Bool(
            d.area.as_ref().is_some_and(|a| a.flags & 2 != 0),
        )),
        reference(0),
        reference(1),
        reference(2),
        data(CacheKind::Bubbles),
        reference(3),
        outline.map(|v| Value::from(format!("#{v}"))),
        Some(Value::Bool(d.secondary)),
        scatter.then_some(Value::from(style)),
        d.trend.map(|v| Value::Bool(v.0)),
        d.trend.map(|v| Value::Bool(v.1)),
    ]
}

fn unsupported() -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "this series needs a compatible BIFF chart, worksheet range or palette entry",
    )
}
fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid chart series property value")
}

fn change<'a>(i: usize, v: Scalar<'a>, sheet: &'a mut String) -> Result<Change<'a>> {
    let text = match v {
        Scalar::Text(s) => s,
        _ => "",
    };
    let token = |tokens: &[&str]| {
        tokens
            .iter()
            .position(|s| s.eq_ignore_ascii_case(text.trim()))
            .map(|n| n as u16)
    };
    Ok(match (i, v) {
        (0..=2, _) => {
            if text.is_empty() || text.chars().any(char::is_control) {
                return Err(invalid());
            }
            let raw = text.trim().strip_prefix('=').unwrap_or(text.trim());
            let (tab, cells) = match raw.rsplit_once('!') {
                Some((prefix, cells)) => {
                    *sheet = match prefix.strip_prefix('\'').and_then(|s| s.strip_suffix('\'')) {
                        Some(s) => s.replace("''", "'"),
                        None => prefix.to_owned(),
                    };
                    (Some(sheet.as_str()), cells)
                },
                None => (None, raw),
            };
            if i == 0 && !text.starts_with('=') && (tab.is_none() || parse_area(cells).is_none()) {
                if text.encode_utf16().count() > 255 {
                    return Err(invalid());
                }
                return Ok(Change::Name(text));
            }
            let area = parse_area(cells).ok_or_else(unsupported)?;
            if area.first_row != area.last_row && area.first_column != area.last_column {
                return Err(invalid());
            }
            Change::Range(Role::ALL[i], tab, area)
        },
        (3 | 8, _) => {
            let raw = text.trim().strip_prefix('#').unwrap_or(text.trim());
            if !raw.bytes().all(|b| b.is_ascii_hexdigit()) {
                return Err(invalid());
            }
            if raw.len() == 8 {
                return Err(unsupported());
            }
            if raw.len() != 6 {
                return Err(invalid());
            }
            let [_, r, g, b] = u32::from_str_radix(raw, 16)
                .map_err(|_| invalid())?
                .to_be_bytes();
            let c = litchi_xls::Color::new(r, g, b);
            if i == 3 {
                Change::Color(c)
            } else {
                Change::MarkerColor(c)
            }
        },
        (4, Scalar::Number(n)) if (0.0..=1584.0).contains(&n) => {
            Change::LineWidth((n * 12700.0).round() as u32)
        },
        (5, _) => Change::Dash(token(DASHES).ok_or_else(|| {
            if token(&[
                "longDash",
                "lgDash",
                "lgDashDot",
                "lgDashDotDot",
                "sysDot",
                "sysDash",
                "sysDashDot",
                "dashDotDot",
            ])
            .is_some()
            {
                unsupported()
            } else {
                invalid()
            }
        })?),
        (6, _) => Change::Marker(token(MARKERS).ok_or_else(|| {
            if text.eq_ignore_ascii_case("auto") || text.contains(':') {
                unsupported()
            } else {
                invalid()
            }
        })?),
        (7, Scalar::Int(n @ 2..=72)) => Change::MarkerSize(n as u16),
        (9, Scalar::Bool(on)) => Change::Smooth(on),
        (10, Scalar::Bool(on)) => Change::Invert(on),
        _ => return Err(invalid()),
    })
}

pub(super) fn set(
    edit: &mut Edit,
    location: &chart::Location,
    index: usize,
    props: &Props<'_>,
    current: &[Option<Value<'static>>],
) -> Result<()> {
    let mut seen = 0u32;
    for (key, value) in props.iter() {
        let name = key.as_str();
        let (i, entry) = TABLE
            .resolve(name)
            .map_err(|e| e.with_property_wire(name))?;
        if seen & (1 << i) != 0 {
            return Err(
                Error::new(Code::InvalidArgument, "duplicate series property")
                    .with_property_wire(name),
            );
        }
        seen |= 1 << i;
        entry
            .prepare(Operation::Set, value, |(), scalar| {
                let v = scalar.ok_or_else(invalid)?;
                // A printed list is a readback of a cache. Only a new range
                // requests a new link. The comparison uses the pre-edit node.
                let original = current[i].as_ref();
                let equal = match (original, &v) {
                    (Some(Value::Number(a)), Scalar::Number(b)) => a == b,
                    (Some(Value::Bool(a)), Scalar::Bool(b)) => a == b,
                    (Some(Value::Int(a)), Scalar::Int(b)) => a == b,
                    (Some(old), Scalar::Text(s)) => old.as_str().is_some_and(|a| match i {
                        3 | 8 => a
                            .trim_start_matches('#')
                            .eq_ignore_ascii_case(s.trim_start_matches('#')),
                        5 | 6 => a.eq_ignore_ascii_case(s),
                        _ => a == *s,
                    }),
                    _ => false,
                };
                if equal {
                    return Ok(());
                }
                let mut sheet = String::new();
                let change = change(i, v, &mut sheet)?;
                match edit.set_chart_series(location, index, change) {
                    Ok(false) if i >= 3 => Err(unsupported()),
                    Ok(_) => Ok(()),
                    Err(Leaf::Refused(_)) => Err(unsupported()),
                    Err(other) => Err(native(other)),
                }
            })
            .map_err(|e| e.with_property_wire(name))?;
    }
    Ok(())
}

#[cfg(test)]
mod tests;
