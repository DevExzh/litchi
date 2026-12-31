//! Shared admission for embedded charts in Word and PowerPoint.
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

fn borrowed(value: Option<Scalar<'_>>) -> Option<&str> {
    match value {
        Some(Scalar::Text(value) | Scalar::Token(value)) => Some(value),
        _ => None,
    }
}

fn text(value: Option<Scalar<'_>>) -> Option<String> {
    borrowed(value).map(str::to_owned)
}

fn emu(value: Option<Scalar<'_>>) -> Option<i64> {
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
                    props.variant =
                        Some(super::parse_variant(borrowed(scalar).unwrap_or_default())?);
                },
                ChartSetter::Title => props.title = text(scalar),
                ChartSetter::Legend => {
                    props.legend = Some(super::parse_legend(borrowed(scalar).unwrap_or_default())?);
                },
                ChartSetter::Categories => {
                    props.categories = Some(super::parse_list(
                        borrowed(scalar).unwrap_or_default(),
                        "categories",
                    )?);
                },
                ChartSetter::CatTitle => props.category_axis_title = text(scalar),
                ChartSetter::AxisTitle => props.value_axis_title = text(scalar),
                ChartSetter::Data => {
                    props.data = Some(super::parse_data(borrowed(scalar).unwrap_or_default())?);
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
                ChartSetter::Numbered(number) => props.numbered_series(
                    usize::from(number) + 1,
                    borrowed(scalar).unwrap_or_default(),
                )?,
                ChartSetter::Dotted(number, field) => props.dotted_series(
                    usize::from(number) + 1,
                    field,
                    borrowed(scalar).unwrap_or_default(),
                )?,
            }
            Ok(())
        });
        result.map_err(|e| e.with_property_wire(key.as_str()))?;
    }
    Ok((props, frame))
}

impl ChartSetter {
    /// The hosts keep their own geometry and read the chart part lazily.
    pub(crate) fn stage(
        self,
        edit: &mut super::ChartEdit,
        size: &mut [Option<i64>; 4],
        name: &'static str,
        scalar: Option<Scalar<'_>>,
        format: litchi_core::FileFormat,
        summary: &mut dyn FnMut() -> Result<std::sync::Arc<super::Summary>>,
    ) -> Result<()> {
        match self {
            ChartSetter::Title => edit.title = Some(text(scalar)),
            ChartSetter::Legend => {
                edit.legend = Some(super::parse_legend(borrowed(scalar).unwrap_or_default())?);
            },
            ChartSetter::Categories => {
                edit.categories = Some(super::parse_list(
                    borrowed(scalar).unwrap_or_default(),
                    "categories",
                )?);
            },
            ChartSetter::CatTitle | ChartSetter::AxisTitle => {
                let role = if matches!(self, ChartSetter::CatTitle) {
                    super::Role::Category
                } else {
                    super::Role::Value
                };
                let summary = summary()?;
                let axis = summary.axis(role).ok_or_else(|| {
                    crate::Error::new(
                        crate::Code::UnsupportedProperty,
                        "the chart has no such axis",
                    )
                    .with_format(format)
                    .with_property_wire(name)
                })?;
                edit.axis_titles.push((axis.id, text(scalar)));
            },
            ChartSetter::Numbered(n) => {
                edit.numbered_set(&*summary()?, n, text(scalar).unwrap_or_default())?
            },
            ChartSetter::Dotted(number, field) => {
                edit.dotted_series(&*summary()?, usize::from(number) + 1, field, text(scalar))?
            },
            ChartSetter::ChartType => {
                edit.chart_type(&*summary()?, borrowed(scalar).unwrap_or_default())?;
            },
            ChartSetter::Data => edit.data(&*summary()?, borrowed(scalar).unwrap_or_default())?,
            ChartSetter::Format(key) => edit.format(&*summary()?, key, name, scalar)?,
            ChartSetter::Geometry(i) => size[usize::from(i)] = emu(scalar),
            #[cfg(feature = "docx")]
            ChartSetter::Alt => unreachable!("chart set admission"),
            ChartSetter::Name => {
                unreachable!("chart set admission")
            },
        }
        Ok(())
    }
}
