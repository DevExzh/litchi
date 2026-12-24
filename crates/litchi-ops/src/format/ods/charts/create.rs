//! Chart add properties shared with Excel and the existing ODF chart editor.
use super::super::feature_write::{invalid, parse_rect};
use super::{Code, Error, Model, Ods, Props, Result, SemanticLimits};
use crate::{
    format::{chart as shared, odf_chart::CHART},
    node::{Value, spec::PropSpec},
    value::{Base, Color, ColorContext, ValueType},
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
];
// The last readable field, chartType, starts the creation inputs.
const FIRST: usize = CHART.len() - 1;
const NUMBERED: usize = INPUTS.len();
const DOTTED: usize = NUMBERED + shared::NUMBERED_SERIES.len();
const COUNT: usize = DOTTED + shared::DOTTED_SERIES.len();

// Only the chart capability report and chart creation need the numbered
// keys. Build their descriptors once, sharing the names with Excel.
pub(in crate::format::ods) static PROPS: std::sync::LazyLock<Vec<PropSpec>> =
    std::sync::LazyLock::new(|| {
        let mut p = Vec::with_capacity(FIRST + COUNT);
        for mut spec in CHART[..FIRST].iter().copied() {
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
            spec.access.get = j == 0;
            spec.access.add = true;
            p.push(spec);
        }
        p
    });

#[cold]
pub(super) fn unsupported(key: &str) -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "this property is unavailable for this ODF chart",
    )
    .with_property_wire(key.to_owned())
}

#[inline(never)]
fn geometry(file: &Ods, sheet: u32, [x, y, w, h]: [u32; 4]) -> Result<[f64; 4]> {
    if w == 0 || h == 0 || x.saturating_add(w) > 16384 || y.saturating_add(h) > 1048576 {
        return Err(invalid("anchor", "chart bounds must fit the worksheet"));
    }
    // Calc's standard grid is 22.58 by 4.52 mm. Explicit line sizes and
    // hidden rows or columns change the corresponding page coordinates.
    let extent = |start: u32, count: u32, rows: bool| {
        (start..start + count)
            .map(|n| {
                let t = if rows {
                    Target::Row(n)
                } else {
                    Target::Column(n)
                };
                if matches!(file.layout_value(sheet, t, 1), Some(Value::Bool(true))) {
                    0.
                } else if let Some(Value::Length(v)) = file.layout_value(sheet, t, 0) {
                    v.emu() as f64 / 360000.
                } else if rows {
                    0.452
                } else {
                    2.258
                }
            })
            .sum()
    };
    Ok([
        extent(0, x, false),
        extent(0, y, true),
        extent(x, w, false),
        extent(y, h, true),
    ])
}

#[cold]
pub(in crate::format::ods) fn frame(
    file: &Ods,
    sheet: u32,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Frame> {
    let mut input = shared::AddProps::default();
    let mut format = Props::new();
    let mut range = None;
    let mut seen = [false; COUNT];
    let mut cells = [0, 0, 8, 15];
    let mut kind_key = "chartType";
    for (key, val) in props.iter() {
        let raw = key.as_str();
        let inputs = &PROPS[FIRST..];
        let Some(i) = inputs
            .iter()
            .position(|p| p.name.eq_ignore_ascii_case(raw))
            .or_else(|| raw.eq_ignore_ascii_case("type").then_some(0))
        else {
            format.push(key.reborrow(), val.reborrow());
            continue;
        };
        let spec = &inputs[i];
        if std::mem::replace(&mut seen[i], true)
            || (i == 4 && seen[5..9].contains(&true))
            || ((5..9).contains(&i) && seen[4])
        {
            return Err(
                Error::new(Code::InvalidArgument, "conflicting chart properties")
                    .with_property_wire(raw.to_owned()),
            );
        }
        let value = val
            .with_coerced(spec.ty, |v| {
                v.map(|s| s.to_string())
                    .ok_or_else(|| invalid(spec.name, "expected a chart value"))
            })
            .map_err(|e| e.with_property_wire(raw.to_owned()))?;
        let result = match i {
            0 => {
                kind_key = raw;
                let variant = shared::parse_variant(&value).map_err(|e| {
                    if e.code() == Code::UnsupportedCapability {
                        unsupported(raw)
                    } else {
                        e
                    }
                })?;
                if variant.three_d || variant.kind.is_extended() {
                    return Err(unsupported(raw));
                }
                input.variant = Some(variant);
                Ok(())
            },
            1 => {
                range = Some(value);
                Ok(())
            },
            2 => {
                input.data = Some(shared::parse_data(&value)?);
                Ok(())
            },
            3 => {
                input.categories = Some(shared::parse_list(&value, "categories")?);
                Ok(())
            },
            4 => {
                let (r, c, end, last) =
                    parse_rect(&value).ok_or_else(|| invalid("anchor", "expected an A1 range"))?;
                cells = [c, r, last - c + 1, end - r + 1];
                Ok(())
            },
            5..=8 => {
                cells[i - 5] = value
                    .parse()
                    .map_err(|_| invalid(spec.name, "expected a nonnegative cell count"))?;
                Ok(())
            },
            NUMBERED..DOTTED => input.numbered_series(i - NUMBERED + 1, &value),
            _ if (i - DOTTED) % 3 == 2 => {
                let color = Color::parse(&value, ColorContext::Drawing)
                    .map_err(|_| invalid(spec.name, "invalid series color"))?;
                let Base::Rgb(rgb) = color.base() else {
                    return Err(unsupported(raw));
                };
                if !rgb.is_opaque() || !color.transforms().is_empty() {
                    return Err(unsupported(raw));
                }
                input.dotted_series(
                    (i - DOTTED) / 3 + 1,
                    shared::SeriesField::Color,
                    &rgb.to_string(),
                )
            },
            _ => input.dotted_series(
                (i - DOTTED) / 3 + 1,
                shared::SERIES_FIELDS[(i - DOTTED) % 3],
                &value,
            ),
        };
        result.map_err(|e| {
            if e.code() == Code::UnsupportedCapability {
                unsupported(raw)
            } else {
                e.with_property_wire(raw.to_owned())
            }
        })?;
    }
    let bounds = geometry(file, sheet, cells)?;
    let mut frame = data::build(
        file,
        sheet,
        kind_key,
        input,
        range.as_deref(),
        bounds,
        limits,
    )?;
    if !format.is_empty() {
        let model = Model::read(&frame.xml, file.odf_options().xml_limits_value())?;
        let values = model.values(&frame.xml, None)?;
        if let Some(xml) = model
            .edit(&frame.xml, None, &format, &values)
            .map_err(|e| {
                if e.code() == Code::UnsupportedCapability
                    && let Some((key, _)) = format
                        .iter()
                        .find(|(k, _)| e.property_wire().is_some_and(|p| k.eq_ignore_ascii_case(p)))
                {
                    return unsupported(key.as_str());
                }
                e
            })?
        {
            frame.xml = xml;
        }
    }
    Ok(frame)
}
