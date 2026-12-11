//! Local DrawingML table-cell borders.

use litchi_drawingml::line::PresetDash;

use crate::opened::Rgb;

/// One edge of a table cell, in DrawingML schema order.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum CellEdge {
    /// Left edge.
    Left,
    /// Right edge.
    Right,
    /// Top edge.
    Top,
    /// Bottom edge.
    Bottom,
    /// Diagonal from top left to bottom right.
    DownDiagonal,
    /// Diagonal from bottom left to top right.
    UpDiagonal,
}

impl CellEdge {
    /// The four outside edges followed by the two diagonals.
    pub const ALL: [Self; 6] = [
        Self::Left,
        Self::Right,
        Self::Top,
        Self::Bottom,
        Self::DownDiagonal,
        Self::UpDiagonal,
    ];

    pub(crate) const fn local(self) -> &'static str {
        match self {
            Self::Left => "lnL",
            Self::Right => "lnR",
            Self::Top => "lnT",
            Self::Bottom => "lnB",
            Self::DownDiagonal => "lnTlToBr",
            Self::UpDiagonal => "lnBlToTr",
        }
    }

    pub(super) fn from_local(local: &[u8]) -> Option<Self> {
        Self::ALL
            .into_iter()
            .find(|edge| edge.local().as_bytes() == local)
    }
}

/// A directly specified RGB stroke or an explicitly invisible cell border.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum CellBorder {
    /// Suppress the stroke, including one inherited from the table style.
    NoFill,
    /// A stroke with explicit width and RGB color.
    Stroke {
        /// Line width in EMU, from zero through 20,116,800.
        width: u32,
        /// Preset dash pattern.
        dash: PresetDash,
        /// Opaque RGB color.
        color: Rgb,
    },
}
