//! Formatting for an individual classic chart axis.
use crate::chart::authoring::Line;
use crate::chart::axis::{AxisCrossBetween, AxisCrossMode, BuiltInUnit};
use crate::chart::types::{AxisOrientation, AxisPosition, AxisType, TickLabelPosition, TickMark};
use crate::color::Rgb;

/// A local change to a chart axis, identified separately by its axis ID.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum AxisChange {
    /// Show the axis, or mark it deleted.
    Visible(bool),
    /// Toggle major gridlines.
    MajorGridlines(bool),
    /// Show and style major gridlines while retaining other axis properties.
    MajorGridlineStyle(Line),
    /// Show and style minor gridlines while retaining other axis properties.
    MinorGridlineStyle(Line),
    /// Toggle minor gridlines.
    MinorGridlines(bool),
    /// Major interval on a value axis.
    MajorUnit(f64),
    /// Minor interval on a value axis.
    MinorUnit(f64),
    /// Logarithmic base, or linear scaling.
    LogBase(Option<f64>),
    /// Explicit tick number format.
    Format(String),
    /// Direction of increasing values.
    Orientation(AxisOrientation),
    /// Side of the plot area.
    Position(AxisPosition),
    /// Major tick marks.
    MajorTick(TickMark),
    /// Minor tick marks.
    MinorTick(TickMark),
    /// Tick label placement.
    TickLabels(TickLabelPosition),
    /// Where the other axis crosses.
    Crosses(AxisCrossMode),
    /// Numeric crossing in place of a crossing mode.
    CrossesAt(f64),
    /// Crossing relative to category boundaries.
    CrossBetween(AxisCrossBetween),
    /// Display divisor on a value axis.
    DisplayUnits(Option<BuiltInUnit>),
    /// Label offset in percent.
    LabelOffset(u32),
    /// Category label interval.
    TickLabelSkip(u32),
    /// Label rotation in units of 1/60000 degree.
    Rotation(i32),
    /// Label size in hundredths of a point, color and typeface.
    Font(Option<u32>, Option<Rgb>, Option<String>),
    /// Axis stroke, or no stroke.
    Line(Option<Line>),
}

impl AxisChange {
    /// Whether the selected axis kind supports this property, independent of its value.
    #[must_use]
    pub const fn applies_to(&self, kind: AxisType) -> bool {
        match self {
            Self::MajorUnit(_)
            | Self::MinorUnit(_)
            | Self::LogBase(_)
            | Self::CrossBetween(_)
            | Self::DisplayUnits(_) => matches!(kind, AxisType::Value),
            Self::LabelOffset(_) => matches!(kind, AxisType::Category | AxisType::Date),
            Self::TickLabelSkip(_) => matches!(kind, AxisType::Category | AxisType::Series),
            _ => true,
        }
    }
}
