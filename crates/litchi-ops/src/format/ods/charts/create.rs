//! Chart add properties shared with Excel and the existing ODF chart editor.
use super::super::feature_write::{invalid, parse_rect};
use super::{Code, Error, Model, Ods, Props, Result, SemanticLimits};
use crate::{
    format::{chart as shared, odf_chart::CHART},
    node::{Value, spec::PropSpec},
    value::ValueType,
};
use litchi_drawingml::chart::authoring::{Kind, Variant};
use litchi_ods::advanced::sheet_features::{charts::Frame, layout::Target};

mod data;

const INPUTS: &[&str] = &[
    "chartType",
    "dataRange",
    "data",
    "categories",
    "anchor",
    "x",
    "y",
    "width",
    "height",
    "name",
];
const NUMBERED: usize = INPUTS.len();
const DOTTED: usize = NUMBERED + shared::NUMBERED_SERIES.len();
const COUNT: usize = DOTTED + shared::DOTTED_SERIES.len();

// Only the chart capability report and chart creation need the numbered
// keys. Build their descriptors once, sharing the names with Excel.
pub(in crate::format::ods) static PROPS: std::sync::LazyLock<Vec<PropSpec>> =
    std::sync::LazyLock::new(|| {
        let mut p = Vec::with_capacity(CHART.len() + COUNT);
        for mut spec in CHART.iter().copied() {
            spec.access.add = spec.access.set;
            p.push(spec);
        }
        for (j, &name) in INPUTS
            .iter()
            .chain(&shared::NUMBERED_SERIES)
            .chain(&shared::DOTTED_SERIES)
            .enumerate()
        {
            let mut spec = PropSpec::new(
                name,
                if (5..9).contains(&j) {
                    ValueType::Int
                } else {
                    ValueType::Text
                },
            );
            spec.access.get = false;
            spec.access.add = true;
            p.push(spec);
        }
        p
    });

/// Property keys do not depend on case.
#[inline(never)]
fn same(a: &str, b: &str) -> bool {
    a.eq_ignore_ascii_case(b)
}

/// A key ODF charts cannot hold. Warning mode skips it by its name.
#[cold]
fn unsupported(key: &str, reason: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, reason).with_property_wire(key.to_owned())
}

/// The page rectangle of a cell rectangle, in centimetres.
#[inline(never)]
pub(in crate::format::ods) fn geometry(
    file: &Ods,
    sheet: u32,
    [x, y, w, h]: [u32; 4],
) -> Result<[f64; 4]> {
    let extents = grid_geometry(file, sheet, [x, y, w, h], [2.258, 0.452])?;
    Ok(extents.map(|v| (v * 1000.).round() / 1000. + 0.))
}

#[inline(never)]
pub(in crate::format::ods) fn grid_geometry(
    file: &Ods,
    sheet: u32,
    [x, y, w, h]: [u32; 4],
    [column_cm, row_cm]: [f64; 2],
) -> Result<[f64; 4]> {
    let size = |line: Target, default: f64| {
        if matches!(file.layout_value(sheet, line, 1), Some(Value::Bool(true))) {
            0.
        } else if let Some(Value::Length(v)) = file.layout_value(sheet, line, 0) {
            v.emu() as f64 / 360_000.
        } else {
            default
        }
    };
    let columns = |from: u32, to: u32| (from..to).map(|n| size(Target::Column(n), column_cm)).sum();
    let runs = file
        .worksheets()?
        .get(sheet as usize)
        .map_or(&[][..], |s| &s.rows);
    // A run of equal rows has one size.
    let rows = |from: u32, to: u32| {
        let (mut sum, mut at) = (0., 0_u32);
        for run in runs {
            let end = at.saturating_add(u32::try_from(run.repeat()).unwrap_or(u32::MAX));
            let first = at.max(from);
            if first < end.min(to) {
                sum += f64::from(end.min(to) - first) * size(Target::Row(first), row_cm);
            }
            at = end;
            if at >= to {
                break;
            }
        }
        sum + f64::from(to - at.clamp(from, to)) * row_cm
    };
    Ok([columns(0, x), rows(0, y), columns(x, x + w), rows(y, y + h)])
}

/// Check a cell rectangle against the sheet, naming the size as Excel does.
fn check_cells([x, y, w, h]: [u32; 4], anchored: bool) -> Result<()> {
    let wide = x.saturating_add(w) > 16_384;
    if w > 0 && h > 0 && !wide && y.saturating_add(h) <= 1_048_576 {
        return Ok(());
    }
    let code = if w == 0 || h == 0 {
        Code::InvalidValue
    } else {
        Code::OutOfRange
    };
    let key = if anchored {
        "anchor"
    } else if w == 0 || wide {
        "width"
    } else {
        "height"
    };
    Err(Error::new(code, "the chart must fit the worksheet").with_property_wire(key))
}

#[cold]
pub(in crate::format::ods) fn frame(
    file: &Ods,
    sheet: u32,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Frame> {
    build(file, sheet, props, limits).map_err(|e| {
        let spelled = e.property_wire().and_then(|name| {
            let alias = match name {
                "chartType" => "type",
                "catTitle" => "htitle",
                "axisTitle" => "vtitle",
                _ => name,
            };
            let mut keys = props.iter().map(|(key, _)| key.as_str());
            keys.clone()
                .find(|key| *key == name)
                .or_else(|| keys.find(|key| same(key, name) || same(key, alias)))
        });
        match spelled {
            Some(key) if e.code() == Code::UnsupportedCapability => {
                unsupported(key, "this property is unavailable for this ODF chart")
            },
            Some(key) => e.with_property_wire(key.to_owned()),
            None => e,
        }
    })
}

#[inline(never)]
fn build(file: &Ods, sheet: u32, props: &Props<'_>, limits: &SemanticLimits) -> Result<Frame> {
    let mut source = data::Source::default();
    let mut format = Props::new();
    let mut seen = [false; COUNT];
    let mut cells = [0, 0, 8, 15];
    let mut anchor = None;
    let mut name = None;
    for (key, val) in props.iter() {
        let raw = key.as_str();
        let (settings, inputs) = PROPS.split_at(CHART.len());
        let Some(i) = inputs
            .iter()
            .position(|p| same(p.name, raw))
            .or_else(|| same(raw, "type").then_some(0))
        else {
            if !settings
                .iter()
                .map(|p| p.name)
                .chain(["htitle", "vtitle"])
                .any(|name| same(name, raw))
            {
                return Err(unsupported(raw, "unknown ODF chart property"));
            }
            format.push(key.reborrow(), val.reborrow());
            continue;
        };
        let spec = &inputs[i];
        if std::mem::replace(&mut seen[i], true) {
            return Err(Error::new(
                Code::InvalidArgument,
                "the chart property was assigned more than once",
            )
            .with_property_wire(raw.to_owned()));
        }
        let input = &mut source.input;
        let assigned = val
            .with_coerced(spec.ty, |v| {
                v.map(|s| s.to_string())
                    .ok_or_else(|| invalid(spec.name, "expected a chart value"))
            })
            .and_then(|value| {
                match i {
                    0 => {
                        let variant = shared::parse_variant(&value)?;
                        if variant.three_d || variant.kind.is_extended() {
                            return Err(unsupported(raw, "ODF has no such chart type"));
                        }
                        input.variant = Some(variant);
                    },
                    1 => source.range = Some(value),
                    2 => input.data = Some(shared::parse_data(&value)?),
                    3 => input.categories = Some(shared::parse_list(&value, "categories")?),
                    4 => {
                        let (r, c, end, last) = parse_rect(&value)
                            .ok_or_else(|| invalid("anchor", "expected an A1 range"))?;
                        anchor = Some([c, r, last - c + 1, end - r + 1]);
                    },
                    5..=8 => {
                        cells[i - 5] = value
                            .parse()
                            .map_err(|_| invalid(spec.name, "expected a nonnegative cell count"))?;
                    },
                    9 if value.chars().any(char::is_control) => {
                        return Err(invalid("name", "the name contains a control character"));
                    },
                    9 => name = Some(value),
                    NUMBERED..DOTTED => {
                        let number = i - NUMBERED + 1;
                        source.numbers[number - 1] = true;
                        input.numbered_series(number, &value)?;
                    },
                    _ => {
                        let number = (i - DOTTED) / 3 + 1;
                        let field = shared::SERIES_FIELDS[(i - DOTTED) % 3];
                        if field != shared::SeriesField::Color {
                            source.numbers[number - 1] = true;
                        }
                        if field == shared::SeriesField::Values
                            && shared::is_range_reference(&value)
                        {
                            source.references[number - 1] = Some(value);
                        } else {
                            input.dotted_series(number, field, &value)?;
                        }
                    },
                }
                Ok(())
            });
        assigned.map_err(|e| e.with_property_wire(raw.to_owned()))?;
    }
    // A range wins over the separate cell counts, as in Excel workbooks.
    let cells = anchor.unwrap_or(cells);
    check_cells(cells, anchor.is_some())?;
    // Warning mode drops one key at a time. Name the series and its color
    // before its values, so that no part of a refused series is left alone.
    source.refused = source
        .references
        .iter()
        .position(Option::is_some)
        .map(|index| {
            let first = DOTTED + index * 3;
            [first, first + 2, first + 1]
                .into_iter()
                .find(|&i| seen[i])
                .map_or("data", |i| PROPS[CHART.len() + i].name)
        });
    let bounds = geometry(file, sheet, cells)?;
    let mut frame = data::frame(file, sheet, source, bounds, limits)?;
    frame.name = name;
    if !format.is_empty() {
        let model = Model::read(&frame.xml, file.odf_options().xml_limits_value())?;
        let values = model.values(&frame.xml, None)?;
        if let Some(xml) = model.edit(&frame.xml, None, &format, &values)? {
            frame.xml = xml;
        }
    }
    Ok(frame)
}
