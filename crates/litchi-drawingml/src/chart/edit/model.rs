//! Small typed edit vocabulary for chart subtrees.

/// A shared data-label switch in a series data-label container.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DataLabelFlag {
    /// Show the legend key beside the data label.
    ShowLegendKey,
    /// Show the point value.
    ShowValue,
    /// Show the category name.
    ShowCategoryName,
    /// Show the series name.
    ShowSeriesName,
    /// Show the percentage.
    ShowPercent,
    /// Show the bubble size.
    ShowBubbleSize,
    /// Show leader lines.
    ShowLeaderLines,
    /// Delete the data labels.
    Deleted,
}

impl DataLabelFlag {
    pub(crate) const fn element(self) -> &'static str {
        match self {
            Self::ShowLegendKey => "showLegendKey",
            Self::ShowValue => "showVal",
            Self::ShowCategoryName => "showCatName",
            Self::ShowSeriesName => "showSerName",
            Self::ShowPercent => "showPercent",
            Self::ShowBubbleSize => "showBubbleSize",
            Self::ShowLeaderLines => "showLeaderLines",
            Self::Deleted => "delete",
        }
    }
}

/// One change to the presentation of a classic chart series.
#[derive(Debug, Clone, Copy, PartialEq)]
#[non_exhaustive]
pub enum SeriesFormat {
    /// Point symbol.
    Marker(crate::chart::types::MarkerStyle),
    /// Symbol size in points, from 2 through 72.
    MarkerSize(u8),
    /// Symbol fill.
    MarkerColor(crate::color::Rgb),
    /// Give visible markers the solid fill of their series line.
    MatchMarkerColor,
    /// Use each visible marker's fill for its outline, preserving hidden outlines.
    MatchMarkerOutline,
    /// Solid fill of a pie or doughnut slice at its zero-based point index.
    SliceColor(u32, crate::color::Argb),
    /// Fill of a data point, or its marker on a line, radar or scatter plot.
    PointColor(u32, crate::color::Argb),
    /// Color columns and bars below the threshold with the first fill, and the rest with the second.
    ColorRule(f64, crate::color::Argb, crate::color::Argb),
    /// Remove a stored threshold and matching point fills.
    #[doc(hidden)]
    ClearColorRule(f64, crate::color::Argb, crate::color::Argb),
    /// Outline of a data point or its marker.
    PointLine(u32, crate::color::Argb),
    /// Offset of a pie or doughnut slice in percent.
    PointExplosion(u32, u32),
    /// Marker symbol at a zero-based data point index.
    PointMarker(u32, crate::chart::types::MarkerStyle),
    /// Marker symbol of a series selected by its stable index.
    SeriesMarker(u32, crate::chart::types::MarkerStyle),
    /// Line width in English metric units.
    Width(u32),
    /// Preset line dash.
    Dash(crate::line::PresetDash),
    /// Outline color or no outline.
    Outline(Option<crate::color::Rgb>),
    /// Outer shadow color, blur and distance in EMUs, angle in 60000ths of a degree and opacity in thousandths of a percent.
    Shadow(Option<(crate::color::Rgb, u32, u32, u32, u32)>),
    /// Fill opacity in thousandths of a percent.
    Alpha(u32),
    /// Opacity for a host with no theme part. Implicit colors use the Office RGB palette.
    AlphaWithoutTheme(u32),
    /// Smooth interpolation of lines.
    Smooth(bool),
    /// Invert the fill of negative points.
    Invert(bool),
    /// Error bar type and magnitude, or remove the error bars.
    ErrorBars(Option<(crate::chart::series::ErrorBarValueType, f64)>),
    /// Trend type, order or period, forward and backward forecasts.
    Trend(Option<(crate::chart::series::TrendlineType, u32, f64, f64)>),
}

/// A series data source, selected independently of the chart family.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SeriesData {
    /// Categories, or X coordinates on a scatter or bubble chart.
    Categories,
    /// Numeric values, or Y coordinates on a scatter or bubble chart.
    Values,
    /// Numeric bubble radii.
    BubbleSize,
}

impl SeriesFormat {
    /// Whether this edit overrides an individual point.
    #[doc(hidden)]
    pub const fn is_point(&self) -> bool {
        matches!(
            self,
            Self::PointColor(..)
                | Self::ColorRule(..)
                | Self::ClearColorRule(..)
                | Self::PointLine(..)
                | Self::PointExplosion(..)
                | Self::PointMarker(..)
        )
    }
}
