//! BIFF chart settings for binary Office documents.

use crate::value::Tokens;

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
}

pub(super) static ORDER: Tokens = Tokens::new(
    "axisOrientation",
    &["minMax", "maxMin"],
    &[("false", 0), ("true", 1)],
);
pub(super) static LINES: Tokens = Tokens::new(
    "gridlines",
    &["none", "true"],
    &[("false", 0), ("hide", 0), ("show", 1)],
);
