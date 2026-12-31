//! Shared admission for the embedded charts that Word and PowerPoint add.
use super::{AddProps, Result, Scalar};
use crate::{
    Props,
    registry::{Entry, Operation},
};

/// Chart assignments.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum ChartSetter {
    ChartType,
    Title,
    Legend,
    Categories,
    CatTitle,
    Name,
    #[cfg(feature = "docx")]
    Alt,
    /// Position and extents in x, y, width, height order.
    Geometry(u8),
    Data,
    AxisTitle,
    /// A formatting key ([`super::FORMAT_PROPS`]).
    Format(super::FormatKey),
    /// `series{N}`, by its zero-based number.
    Numbered(u8),
    /// `series{N}.name`, `.values` or `.color`, by the zero-based number.
    Dotted(u8, super::SeriesField),
}

#[derive(Default)]
pub(crate) struct Frame {
    pub(crate) name: Option<String>,
    #[cfg(feature = "docx")]
    pub(crate) alt: Option<String>,
    pub(crate) geometry: [Option<i64>; 4],
}

pub(crate) fn text(value: Option<Scalar<'_>>) -> Option<String> {
    match value {
        Some(Scalar::Text(value) | Scalar::Token(value)) => Some(value.to_owned()),
        _ => None,
    }
}

pub(crate) fn emu(value: Option<Scalar<'_>>) -> Option<i64> {
    match value {
        Some(Scalar::Length(length)) => Some(length.emu()),
        _ => None,
    }
}

type Resolve = fn(&str) -> Result<(usize, Entry<ChartSetter>)>;

pub(crate) fn parse(
    input: &Props<'_>,
    resolve: Resolve,
    validate_name: fn(&str) -> Result<()>,
) -> Result<(AddProps, Frame)> {
    let mut props = AddProps::default();
    let mut frame = Frame::default();
    let mut assigned = super::Assigned::default();
    for (key, value) in super::defaults::type_first(input) {
        let (index, entry) =
            resolve(key.as_str()).map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
        assigned.assign(index, entry.spec.name, key.as_str())?;
        let entry = super::axis::input(&entry);
        let result = entry.prepare(Operation::Add, value, |setter, scalar| {
            match setter {
                ChartSetter::ChartType => {
                    props.variant = Some(super::parse_variant(&text(scalar).unwrap_or_default())?);
                },
                ChartSetter::Title => props.title = text(scalar),
                ChartSetter::Legend => {
                    props.legend = Some(super::parse_legend(&text(scalar).unwrap_or_default())?);
                },
                ChartSetter::Categories => {
                    props.categories = Some(super::parse_list(
                        &text(scalar).unwrap_or_default(),
                        "categories",
                    )?);
                },
                ChartSetter::CatTitle => props.category_axis_title = text(scalar),
                ChartSetter::AxisTitle => props.value_axis_title = text(scalar),
                ChartSetter::Data => {
                    props.data = Some(super::parse_data(&text(scalar).unwrap_or_default())?);
                },
                ChartSetter::Name => {
                    let name = text(scalar);
                    if let Some(value) = &name {
                        validate_name(value)?;
                    }
                    frame.name = name;
                },
                #[cfg(feature = "docx")]
                ChartSetter::Alt => frame.alt = text(scalar),
                ChartSetter::Geometry(i) => frame.geometry[usize::from(i)] = emu(scalar),
                ChartSetter::Format(key) => props.format(key, scalar)?,
                ChartSetter::Numbered(number) => props
                    .numbered_series(usize::from(number) + 1, &text(scalar).unwrap_or_default())?,
                ChartSetter::Dotted(number, field) => props.dotted_series(
                    usize::from(number) + 1,
                    field,
                    &text(scalar).unwrap_or_default(),
                )?,
            }
            Ok(())
        });
        result.map_err(|e| e.with_property_wire(key.as_str()))?;
    }
    Ok((props, frame))
}
