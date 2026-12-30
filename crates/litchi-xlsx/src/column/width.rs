//! Checked column widths in character units.

use thiserror::Error;

/// Checked `SpreadsheetML` column width in character units.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Width(u64);

impl Width {
    /// Validate the Office column-width range `0..=255`.
    pub const fn new(value: f64) -> Result<Self, WidthError> {
        if !(value >= 0.0 && value <= 255.0) {
            return Err(WidthError { value });
        }
        let normalized = if value == 0.0 { 0.0 } else { value };
        Ok(Self(normalized.to_bits()))
    }

    /// Return the width in `SpreadsheetML` character units.
    #[must_use]
    pub const fn get(self) -> f64 {
        f64::from_bits(self.0)
    }

    /// Repair an out-of-domain read value.
    ///
    /// A width past 255 characters (including `+inf`) clamps to 255, the
    /// Office ceiling. A negative or `NaN` width yields `None`, so the
    /// columns read with the sheet's default width — what LibreOffice does
    /// with a non-positive `width`.
    pub(crate) fn clamped(value: f64) -> Option<Self> {
        if value.is_nan() || value < 0.0 {
            return None;
        }
        Self::new(value.min(255.0)).ok()
    }

    /// The width of a column without its own, from the attributes of
    /// `sheetFormatPr`. A `col` record has to state it: Excel hides the
    /// columns of a record without a width.
    pub(crate) fn sheet_default(base: Option<u8>, default: Option<f64>) -> Self {
        default.and_then(Self::clamped).unwrap_or_else(|| {
            // Excel adds 5 pixels of padding to the digits, 7 pixels each,
            // and rounds the sum up to a multiple of 8 pixels.
            let digits = u32::from(base.unwrap_or(8));
            let pixels = (digits * 7 + 5).next_multiple_of(8);
            let width = (f64::from(pixels) / 7.0 * 256.0).floor() / 256.0;
            Self(width.min(255.0).to_bits())
        })
    }
}

/// Invalid `SpreadsheetML` column width.
#[derive(Debug, Clone, Copy, PartialEq, Error)]
#[error("column width {value} is outside the finite Office range 0..=255")]
pub struct WidthError {
    value: f64,
}

impl WidthError {
    /// Rejected numeric value.
    #[must_use]
    pub const fn value(self) -> f64 {
        self.value
    }
}

/// Convenient checked-or-raw input for [`Width`].
#[derive(Debug, Clone, Copy, PartialEq)]
#[non_exhaustive]
pub enum WidthAt {
    /// A width that has already been checked.
    Checked(Width),
    /// A raw width validated when resolved.
    Value(f64),
}

impl WidthAt {
    /// Resolve this input into a checked width.
    pub const fn resolve(self) -> Result<Width, WidthError> {
        match self {
            Self::Checked(width) => Ok(width),
            Self::Value(value) => Width::new(value),
        }
    }
}

impl From<Width> for WidthAt {
    fn from(value: Width) -> Self {
        Self::Checked(value)
    }
}

impl From<f64> for WidthAt {
    fn from(value: f64) -> Self {
        Self::Value(value)
    }
}

macro_rules! width_inputs {
    ($($input:ty),+ $(,)?) => {
        $(
            impl From<$input> for WidthAt {
                fn from(value: $input) -> Self {
                    Self::Value(f64::from(value))
                }
            }
        )+
    };
}

width_inputs!(f32, u8, u16, u32, i8, i16, i32);
