//! BIFF chart settings for binary Office documents.

use crate::value::{Scalar, Tokens};
use crate::{Code, Error, Result};
use litchi_xls::chart::{AxisKind, Property, ValueAxisChange};

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum ChartKey {
    Minimum,
    Maximum,
    Major,
    Minor,
    Title,
    Orientation,
    Gridlines,
    MinorGridlines,
    CatTitle,
    AxisTitle,
    GapWidth,
    Overlap,
    VaryColors,
    #[cfg(feature = "xls")]
    Plot(u8),
    #[cfg(feature = "xls")]
    Axis(AxisKey),
    #[cfg(feature = "xls")]
    Series(SeriesKey),
}

/// Chart keys that apply to all of its series.
#[cfg(feature = "xls")]
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum SeriesKey {
    LineWidth,
    LineDash,
    Marker,
    MarkerSize,
    MarkerColor,
    ShowMarker,
    Smooth,
    InvertIfNegative,
    Colors,
    Categories,
}

/// Settings of one or more axes, and the borders with the same line grammar.
#[cfg(feature = "xls")]
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum AxisKey {
    CatVisible,
    ValVisible,
    Visible,
    Line,
    CatLine,
    ValLine,
    Major,
    Minor,
    Labels,
    Crosses,
    CrossesAt,
    Between,
    LogBase,
    Format,
    Rotation,
    Offset,
    Skip,
    ChartBorder,
    PlotBorder,
}

static ORDER: Tokens = Tokens::new(
    "axisOrientation",
    &["minMax", "maxMin"],
    &[("false", 0), ("true", 1)],
);
static LINES: Tokens = Tokens::new(
    "gridlines",
    &["none", "true"],
    &[("false", 0), ("hide", 0), ("show", 1)],
);

/// Interpret a registry-coerced value. A title borrows its original text
/// independently of the temporary buffer used for scalar coercion.
pub(super) fn setting<'a>(
    key: ChartKey,
    scalar: Option<Scalar<'_>>,
    title: Option<&'a str>,
    axis: Option<AxisKind>,
    scale: &mut ValueAxisChange,
) -> Result<Option<Property<'a>>> {
    use AxisKind::{CategoryOrHorizontal, ValueOrVertical};
    use ChartKey::*;
    let bad = || Error::new(Code::InvalidValue, "invalid chart property value");
    let flag = |tokens: &Tokens| match scalar {
        Some(Scalar::Text(s)) => tokens.index(s).map(|i| i == 1).ok_or_else(bad),
        _ => Err(bad()),
    };
    let role = axis.unwrap_or(ValueOrVertical);
    Ok(Some(match (key, scalar) {
        (Minimum | Maximum | Major | Minor, Some(Scalar::Number(n))) => {
            if role != ValueOrVertical {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "select a linear value axis",
                ));
            }
            let slot = match key {
                Minimum => &mut scale.minimum,
                Maximum => &mut scale.maximum,
                Major => &mut scale.major_unit,
                _ => &mut scale.minor_unit,
            };
            *slot = Some(n);
            return Ok(None);
        },
        (Title | CatTitle | AxisTitle, _) => {
            let text = title.ok_or_else(bad)?;
            match key {
                CatTitle => Property::AxisTitle(CategoryOrHorizontal, text),
                Title if axis.is_none() => Property::Title(text),
                Title if text.eq_ignore_ascii_case("none") => Property::RemoveAxisTitle(role),
                _ => Property::AxisTitle(role, text),
            }
        },
        (GapWidth, Some(Scalar::Int(n))) => Property::GapWidth(n.try_into().map_err(|_| bad())?),
        (Overlap, Some(Scalar::Int(n))) => Property::Overlap(n.try_into().map_err(|_| bad())?),
        (VaryColors, Some(Scalar::Bool(b))) => Property::VaryColors(b),
        (Orientation, _) => Property::Reversed(role, flag(&ORDER)?),
        (Gridlines | MinorGridlines, _) => {
            let on = match scalar {
                Some(Scalar::Bool(b)) => b,
                _ => flag(&LINES)?,
            };
            if key == Gridlines {
                Property::MajorGridlines(role, on)
            } else {
                Property::MinorGridlines(role, on)
            }
        },
        _ => return Err(bad()),
    }))
}
