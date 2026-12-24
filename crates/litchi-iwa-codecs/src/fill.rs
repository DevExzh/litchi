//! Color and gradient values for native iWork fills.

/// RGB color space understood by native fill writers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RgbSpace {
    Srgb,
    DisplayP3,
}

/// Primitive validated color used by solid and gradient writes.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ColorWrite {
    pub red: f32,
    pub green: f32,
    pub blue: f32,
    pub alpha: f32,
    pub rgb_space: RgbSpace,
}

impl ColorWrite {
    #[must_use]
    pub const fn new(red: f32, green: f32, blue: f32, alpha: f32, rgb_space: RgbSpace) -> Self {
        Self {
            red,
            green,
            blue,
            alpha,
            rgb_space,
        }
    }
}

/// Gradient kind for a native fill.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum GradientKind {
    Linear,
    Radial,
}

/// One native gradient stop. Values use the exact fraction/inflection
/// scalars consumed by `TSD.GradientArchive`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct GradientStopWrite {
    pub color: ColorWrite,
    pub fraction: f32,
    pub inflection: f32,
}

/// Native gradient fill. The stop slice is borrowed for the duration of rewrite.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct GradientWrite<'source> {
    pub kind: GradientKind,
    pub stops: &'source [GradientStopWrite],
    pub opacity: f32,
    pub advanced: bool,
    pub angle_radians: f32,
}
