//! Workbook series vocabulary, following the XLSX series units.
use super::feature_write::{native, parse_area};
use crate::node::{Value, spec::PropSpec};
use crate::registry::{
    Access, Alias, Constraint, Entry, Operation, PropAlias, PropertyIndex, Table,
};
use crate::value::{
    Color, ColorContext, Scalar,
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

// Only the index and the shared readable descriptors need runtime storage.
const fn table() -> Table<(), 21, 2> {
    Table::new(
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
        [
            Alias {
                name: "title",
                entry: 0,
            },
            Alias {
                name: "marker.color",
                entry: 8,
            },
        ],
    )
}
static INDEX: PropertyIndex<21, 2> = table().index;
pub(super) static PROPS: &[PropSpec] = &table().readable();
pub(crate) static ALIASES: &[PropAlias] = &table().prop_aliases();

static MARKERS: &[&str] = &[
    "none", "square", "diamond", "triangle", "x", "star", "dot", "dash", "circle", "plus",
];
static DASHES: &[&str] = &["solid", "dash", "dot", "dashDot", "sysDashDotDot"];
static WIDTHS: &[f64] = &[0.25, 1., 2., 3.];

fn rgb(bytes: &[u8]) -> String {
    format!("{:02X}{:02X}{:02X}", bytes[0], bytes[1], bytes[2])
}

/// All series children of a chart share this lazy projection. Chart and
/// axis queries stop at the inventory, without reading any linked cells.
pub(crate) struct Rows {
    source: chart::SeriesSource,
    pub(super) parent: u32,
    rows: std::sync::OnceLock<Vec<Row>>,
}

struct Row {
    values: Vec<Option<Value<'static>>>,
    auxiliary: bool,
    // A matching XML value still needs its classic BIFF counterpart checked.
    verify: u32,
}

impl Rows {
    pub(super) fn new(source: chart::SeriesSource, parent: u32) -> Self {
        Self {
            source,
            parent,
            rows: Default::default(),
        }
    }
    pub(super) fn entry(&self) -> &chart::Entry {
        self.source.entry()
    }
    fn row(&self, index: u32) -> Option<&Row> {
        self.rows
            .get_or_init(|| {
                self.source
                    .series()
                    .unwrap_or_default()
                    .iter()
                    .enumerate()
                    .map(|(i, d)| values(self.entry(), i, d))
                    .collect()
            })
            .get(index as usize)
    }
    pub(super) fn value(&self, index: u32, key: usize) -> Option<&Value<'static>> {
        self.row(index)?.values.get(key)?.as_ref()
    }
    /// The series drawn from data, without trendlines and error bars.
    pub(super) fn plotted(&self) -> impl Iterator<Item = u32> + '_ {
        (0..self.entry().chart.series.len() as u32)
            .filter(|&i| self.row(i).is_some_and(|row| !row.auxiliary))
    }
    pub(super) fn name(&self, index: u32) -> Option<&str> {
        self.value(index, 0)?.as_str()
    }
}

fn values(entry: &chart::Entry, index: usize, d: &SeriesDetails) -> Row {
    let c = &entry.chart;
    let s = &c.series[index];
    let data = |kind: CacheKind| {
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
    };
    let group = c
        .groups
        .iter()
        .find(|g| g.order == s.chart_group)
        .map(|g| &g.kind);
    let scatter = matches!(group, Some(GroupKind::Scatter { flags, .. }) if flags & 1 == 0);
    let line = scatter
        || matches!(
            group,
            Some(GroupKind::Line { .. } | GroupKind::Radar { filled: false, .. })
        );
    let stroke = d.line.as_ref().filter(|l| l.pattern != 5);
    let marker = d.marker.filter(|_| line);
    // An automatic group format has no color or width of its own.
    let known = |flags: u16| !d.inherited || flags & 1 == 0;
    let drawn = stroke.filter(|l| known(l.flags));
    let sized = marker.filter(|_| known(u16::from(d.marker_auto)));
    let name = s.name.clone().or_else(|| match d.linked[0].first()? {
        chart::Value::Text(v) => Some(v.clone()),
        chart::Value::Number(n) => Some(n.to_string()),
        _ => None,
    });
    let shape = |i: usize, path: &str, attr: &[u8]| {
        if i == 0 && d.stale_line {
            return None;
        }
        crate::format::chart_attr::get(d.shapes[i].as_ref()?.stream(), path, attr)
    };
    let color = |i, path| {
        shape(i, path, b"val")
            .filter(|v| v.len() == 6 && v.bytes().all(|b| b.is_ascii_hexdigit()))
            .map(|v| v.to_ascii_uppercase())
    };
    // XLSX exposes scheme names only for outlines. An indexed fallback
    // in the classic records is not an explicit RGB override.
    let scheme = shape(0, "ln solidFill schemeClr", b"val");
    let mut verify = 0;
    let outline = drawn.and_then(|l| {
        if let Some(v) = color(0, "ln solidFill srgbClr") {
            if line {
                verify |= 1 << 3;
            }
            Some(v)
        } else if scheme.is_none() {
            Some(rgb(&l.color))
        } else {
            None
        }
    });
    let fill = if line {
        outline.clone()
    } else if let Some(v) = color(0, "solidFill srgbClr") {
        verify |= 1 << 3;
        Some(v)
    } else if shape(0, "solidFill schemeClr", b"val").is_some() {
        None
    } else {
        d.fill.map(|v| rgb(&v)).or_else(|| {
            d.area
                .as_ref()
                .filter(|a| a.pattern != 0 && known(a.flags))
                .map(|a| rgb(&a.foreground))
        })
    };
    let interior = sized.filter(|_| !d.marker_hidden).and_then(|m| {
        if shape(1, "solidFill schemeClr", b"val").is_some() {
            return None;
        }
        let v = color(1, "solidFill srgbClr")
            .or_else(|| d.fill.map(|v| rgb(&v)))
            .unwrap_or_else(|| rgb(&m.2));
        Some(Value::from(format!("#{v}")))
    });
    let extended = shape(0, "ln", b"w").and_then(|s| s.parse::<u32>().ok());
    if extended.is_some() {
        verify |= 1 << 4;
    }
    let width = extended.map(|n| f64::from(n) / 12700.).or_else(|| {
        WIDTHS
            .get(usize::try_from(i32::from(drawn?.weight) + 1).ok()?)
            .copied()
    });
    let extended = shape(0, "ln prstDash", b"val");
    if extended.is_some() {
        verify |= 1 << 5;
    }
    let dash = extended.or_else(|| Some(DASHES.get(drawn?.pattern as usize)?.to_string()));
    let points = marker.is_some_and(|m| m.0 != 0);
    let style = match (stroke.is_some(), points, d.smooth.unwrap_or(false)) {
        (false, true, _) => "marker",
        (false, false, _) => "none",
        (true, true, true) => "smoothMarker",
        (true, false, true) => "smooth",
        (true, true, false) => "lineMarker",
        _ => "line",
    };
    let reference = |k: usize| d.references[k].clone().map(Value::from);
    let values = vec![
        name.map(Value::from),
        data(CacheKind::Values),
        data(CacheKind::Categories),
        fill.map(Value::from),
        width.and_then(Value::number),
        dash.map(Value::from),
        marker
            .and_then(|m| MARKERS.get(m.0 as usize).copied())
            .map(Value::from),
        sized.map(|m| Value::from(m.1 / 20)),
        interior,
        d.smooth.filter(|_| line).map(Value::Bool),
        matches!(group, Some(GroupKind::Bar { .. })).then_some(Value::Bool(
            d.area.as_ref().is_some_and(|a| a.flags & 2 != 0),
        )),
        reference(0),
        reference(1),
        reference(2),
        data(CacheKind::Bubbles),
        reference(3),
        scheme
            .map(Value::from)
            .or_else(|| outline.map(|v| Value::from(format!("#{v}")))),
        Some(Value::Bool(d.secondary)),
        (scatter && (points || d.line.is_some())).then_some(Value::from(style)),
        d.trend.map(|v| Value::Bool(v.0)),
        d.trend.map(|v| Value::Bool(v.1)),
    ];
    Row {
        values,
        auxiliary: d.auxiliary,
        verify,
    }
}

fn refused(reason: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, reason)
}
fn unsupported() -> Error {
    refused("the chart does not have an editable record for this series property")
}
fn bad_name() -> Error {
    refused("an XLS series name needs 1 to 255 UTF-16 code units without control characters")
}
fn bad_color() -> Error {
    refused("use an opaque RGB color or a color name for an XLS chart series")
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
            if i == 0 && (text.is_empty() || text.chars().any(char::is_control)) {
                return Err(bad_name());
            }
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
            let area = parse_area(cells);
            if i == 0 && !text.starts_with('=') && (tab.is_none() || area.is_none()) {
                if text.encode_utf16().count() > 255 {
                    return Err(bad_name());
                }
                return Ok(Change::Name(text));
            }
            let area = area.ok_or_else(|| {
                refused(match cells.split_once(':') {
                    Some((a, b)) if parse_area(a).is_some() && parse_area(b).is_some() => {
                        "write the range from its top-left to its bottom-right cell, such as A2:A5"
                    },
                    _ => "use one worksheet range, such as Sheet1!A2:A5, for this series property",
                })
            })?;
            if area.first_row != area.last_row && area.first_column != area.last_column {
                return Err(invalid());
            }
            Change::Range(Role::ALL[i], tab, area)
        },
        (3 | 8, _) => {
            let c = super::style::rgb(Some(v)).ok_or_else(bad_color)?;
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
            ])
            .is_some()
            {
                refused("use solid, dash, dot, dashDot or sysDashDotDot for an XLS chart series")
            } else {
                invalid()
            }
        })?),
        (6, _) => Change::Marker(token(MARKERS).ok_or_else(|| {
            if text.eq_ignore_ascii_case("auto") || text.contains(':') {
                refused("use a marker symbol without a size or automatic choice")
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

fn normalize(i: usize, v: Scalar<'_>) -> Result<Value<'static>> {
    if let Scalar::Text(text) = v {
        match i {
            3 | 8 => {
                if ["auto", "none"]
                    .iter()
                    .any(|s| s.eq_ignore_ascii_case(text.trim()))
                {
                    return Err(bad_color());
                }
                let c = Color::parse(text, ColorContext::Spreadsheet).map_err(|_| invalid())?;
                return Ok(Value::Color(c));
            },
            5 if text.trim().eq_ignore_ascii_case("dashDotDot") => {
                return Ok(Value::from("sysdashdotdot"));
            },
            5 | 6 => return Ok(Value::from(text.trim().to_ascii_lowercase())),
            _ => (),
        }
    }
    Ok(Value::from(v).into_owned())
}

pub(super) fn set(edit: &mut Edit, rows: &Rows, index: u32, props: &Props<'_>) -> Result<()> {
    let mut seen = [const { None }; 11];
    for (key, value) in props.iter() {
        let name = key.as_str();
        let i = INDEX
            .resolve(name, &|i| PROPS[i].name)
            .map_err(|e| e.with_property_wire(name))?;
        let spec = PROPS[i];
        if !spec.access.set {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "this series property is read-only",
            )
            .with_property_wire(name));
        }
        let value = settable(spec.name, spec.ty)
            .prepare(Operation::Set, value, |(), v| {
                normalize(i, v.ok_or_else(invalid)?)
            })
            .map_err(|e| e.with_property_wire(name))?;
        if let Some((_, old)) = &seen[i] {
            if *old != value {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "conflicting values for the same series property",
                )
                .with_property_wire(name));
            }
        } else {
            seen[i] = Some((name, value));
        }
    }
    let original = rows.row(index).ok_or_else(unsupported)?;
    for (i, slot) in seen.into_iter().enumerate() {
        let Some((name, value)) = slot else { continue };
        // Compare with the same pre-edit row for every assignment.
        let equal = original.values[i]
            .as_ref()
            .is_some_and(|old| normalize(i, old.as_scalar()).is_ok_and(|v| v == value));
        if equal && original.verify & (1 << i) == 0 {
            continue;
        }
        let mut sheet = String::new();
        let change = match change(i, value.as_scalar(), &mut sheet) {
            Ok(change) => change,
            // The shape stream can hold dashes without a classic pattern.
            Err(_) if equal => continue,
            Err(e) => return Err(e.with_property_wire(name)),
        };
        match edit.set_chart_series(&rows.entry().location, index as usize, change) {
            Ok(false) if i >= 3 && !equal => return Err(unsupported().with_property_wire(name)),
            Ok(_) => (),
            // The shape stream, which Excel draws, already holds this value
            // and its classic record is not editable.
            Err(Leaf::Refused(_)) if equal => (),
            Err(Leaf::Refused(e)) => {
                return Err(
                    Error::new(Code::UnsupportedProperty, e.reason()).with_property_wire(name)
                );
            },
            Err(other) => return Err(native(other).with_property_wire(name)),
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests;
