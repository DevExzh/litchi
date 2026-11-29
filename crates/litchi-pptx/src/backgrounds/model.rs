//! Package-independent slide background values and XML codec.
//!
//! This module owns the `PresentationML` semantic model for slide backgrounds
//! and the package-free `<p:bg>`/`DrawingML` fill codec. Relationship lookup and
//! image-part loading remain responsibilities of the package host.

use crate::format::ImageFormat;
use litchi_drawingml::color::{Argb, Scheme};

const MAX_UNKNOWN_COLOR_TOKEN_CHARS: usize = 256;

/// Invalid or unbounded background color input.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum BackgroundColorError {
    /// A color token is not six or eight hexadecimal digits.
    InvalidHex,
    /// A producer token is empty or exceeds the bounded retention size.
    TokenOutOfRange,
    /// A producer token contains an XML 1.0 forbidden character.
    InvalidXmlCharacter,
    /// A gradient position or angle is outside its supported domain.
    InvalidGradientDomain,
}

impl std::fmt::Display for BackgroundColorError {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(match self {
            Self::InvalidHex => "background color must be six or eight hexadecimal digits",
            Self::TokenOutOfRange => "background color token is empty or too long",
            Self::InvalidXmlCharacter => "background color token contains an invalid XML character",
            Self::InvalidGradientDomain => "gradient value is outside its supported domain",
        })
    }
}

impl std::error::Error for BackgroundColorError {}

/// A background color choice with the source element retained for unknown
/// producer tokens.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum BackgroundColor {
    /// Direct sRGB color, optionally with an explicit alpha byte.
    Rgb(Argb),
    /// Theme-bound color.
    Scheme(Scheme),
    /// A future token from an sRGB color element.
    UnknownSrgb(UnknownColorToken),
    /// A future token from a scheme color element.
    UnknownScheme(UnknownColorToken),
}

/// A bounded unknown color token retained from producer wire data.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct UnknownColorToken(String);

impl UnknownColorToken {
    fn new(value: &str) -> Result<Self, BackgroundColorError> {
        if value.is_empty() || value.chars().count() > MAX_UNKNOWN_COLOR_TOKEN_CHARS {
            return Err(BackgroundColorError::TokenOutOfRange);
        }
        if value.chars().any(|character| {
            !matches!(
                character as u32,
                0x9 | 0xA | 0xD | 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF
            )
        }) {
            return Err(BackgroundColorError::InvalidXmlCharacter);
        }
        Ok(Self(value.to_owned()))
    }

    fn as_str(&self) -> &str {
        &self.0
    }
}

impl BackgroundColor {
    /// Parse a convenience token, retaining unknown values as scheme tokens.
    #[must_use = "use the validated background color"]
    pub fn parse(value: &str) -> Result<Self, BackgroundColorError> {
        if let Ok(color) = value.parse::<Argb>() {
            Ok(Self::Rgb(color))
        } else if let Some(scheme) = Scheme::from_token(value) {
            Ok(Self::Scheme(scheme))
        } else {
            Ok(Self::UnknownScheme(UnknownColorToken::new(value)?))
        }
    }

    /// Parse a direct sRGB token while retaining malformed producer values.
    #[must_use = "use the validated sRGB color"]
    pub fn srgb(value: &str) -> Result<Self, BackgroundColorError> {
        match value.parse::<Argb>() {
            Ok(color) => Ok(Self::Rgb(color)),
            Err(_) => UnknownColorToken::new(value).map(Self::UnknownSrgb),
        }
    }

    /// Parse a scheme token while retaining future values.
    #[must_use = "use the validated scheme color"]
    pub fn scheme(value: &str) -> Result<Self, BackgroundColorError> {
        Scheme::from_token(value)
            .map(Self::Scheme)
            .map(Ok)
            .unwrap_or_else(|| UnknownColorToken::new(value).map(Self::UnknownScheme))
    }

    /// Return the original lexical token.
    #[must_use]
    pub fn token(&self) -> String {
        match self {
            Self::Rgb(value) => value.to_string(),
            Self::Scheme(value) => value.token().to_owned(),
            Self::UnknownSrgb(value) | Self::UnknownScheme(value) => value.as_str().to_owned(),
        }
    }

    /// Return the element local name used on the wire.
    #[must_use]
    pub fn element(&self) -> &'static str {
        match self {
            Self::Rgb(_) | Self::UnknownSrgb(_) => "srgbClr",
            Self::Scheme(_) | Self::UnknownScheme(_) => "schemeClr",
        }
    }
}

impl From<Argb> for BackgroundColor {
    fn from(value: Argb) -> Self {
        Self::Rgb(value)
    }
}

impl From<Scheme> for BackgroundColor {
    fn from(value: Scheme) -> Self {
        Self::Scheme(value)
    }
}

impl std::fmt::Display for BackgroundColor {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Rgb(value) => write!(formatter, "{value}"),
            Self::Scheme(value) => formatter.write_str(value.token()),
            Self::UnknownSrgb(value) | Self::UnknownScheme(value) => {
                formatter.write_str(value.as_str())
            },
        }
    }
}

/// Slide background configuration.
///
/// Represents the background fill for a slide.
#[derive(Debug, Clone, PartialEq)]
pub enum SlideBackground {
    /// No background (transparent)
    None,
    /// Solid color background
    Solid {
        /// RGB color in hexadecimal format (e.g., "FFFFFF" for white)
        color: BackgroundColor,
    },
    /// Gradient background
    Gradient {
        /// Gradient type (linear or radial)
        gradient_type: GradientType,
        /// Gradient angle in degrees (0-360, for linear gradients)
        angle: Option<f64>,
        /// Gradient stops (position 0.0-1.0, color pairs)
        stops: Vec<GradientStop>,
    },
    /// Picture/image background
    Picture {
        /// Image data (will be embedded)
        image_data: Vec<u8>,
        /// Image format
        format: ImageFormat,
        /// How the image should be displayed
        style: PictureStyle,
    },
    /// Pattern background
    Pattern {
        /// Pattern type
        pattern_type: PatternType,
        /// Foreground color
        fg_color: BackgroundColor,
        /// Background color
        bg_color: BackgroundColor,
    },
}

/// Gradient type for gradient backgrounds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum GradientType {
    /// Linear gradient
    Linear,
    /// Radial gradient (from center)
    Radial,
    /// Rectangular gradient
    Rectangular,
    /// Path gradient
    Path,
}

/// A gradient stop (position and color).
#[derive(Debug, Clone, PartialEq)]
pub struct GradientStop {
    /// Position from 0.0 to 1.0
    pub(crate) position: f64,
    /// RGB color in hex format
    pub(crate) color: BackgroundColor,
}

impl GradientStop {
    /// Construct a checked gradient stop.
    pub fn new(position: f64, color: BackgroundColor) -> crate::error::Result<Self> {
        if !position.is_finite() || !(0.0..=1.0).contains(&position) {
            return Err(crate::error::Error::BackgroundColor(
                BackgroundColorError::InvalidGradientDomain,
            ));
        }
        Ok(Self { position, color })
    }

    /// Return the normalized stop position.
    #[must_use]
    pub const fn position(&self) -> f64 {
        self.position
    }

    /// Return the stop color.
    #[must_use]
    pub fn color(&self) -> &BackgroundColor {
        &self.color
    }
}

/// Picture display style for picture backgrounds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PictureStyle {
    /// Stretch to fill the slide
    Stretch,
    /// Fit within the slide (maintain aspect ratio)
    Fit,
    /// Tile the image
    Tile,
    /// Center the image
    Center,
}

/// Pattern type for pattern backgrounds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PatternType {
    /// 5% dotted pattern
    Pct5,
    /// 10% dotted pattern
    Pct10,
    /// 20% dotted pattern
    Pct20,
    /// 25% dotted pattern
    Pct25,
    /// 30% dotted pattern
    Pct30,
    /// 40% dotted pattern
    Pct40,
    /// 50% dotted pattern
    Pct50,
    /// 60% dotted pattern
    Pct60,
    /// 70% dotted pattern
    Pct70,
    /// 75% dotted pattern
    Pct75,
    /// 80% dotted pattern
    Pct80,
    /// 90% dotted pattern
    Pct90,
    /// Horizontal lines
    Horizontal,
    /// Vertical lines
    Vertical,
    /// Light horizontal lines
    LightHorizontal,
    /// Light vertical lines
    LightVertical,
    /// Dark horizontal lines
    DarkHorizontal,
    /// Dark vertical lines
    DarkVertical,
    /// Narrow horizontal lines
    NarrowHorizontal,
    /// Narrow vertical lines
    NarrowVertical,
    /// Dashed horizontal lines
    DashedHorizontal,
    /// Dashed vertical lines
    DashedVertical,
    /// Diagonal lines (top-left to bottom-right)
    DownDiagonal,
    /// Diagonal lines (bottom-left to top-right)
    UpDiagonal,
    /// Light down diagonal
    LightDownDiagonal,
    /// Light up diagonal
    LightUpDiagonal,
    /// Dark down diagonal
    DarkDownDiagonal,
    /// Dark up diagonal
    DarkUpDiagonal,
    /// Wide down diagonal
    WideDownDiagonal,
    /// Wide up diagonal
    WideUpDiagonal,
    /// Dashed down diagonal
    DashedDownDiagonal,
    /// Dashed up diagonal
    DashedUpDiagonal,
    /// Crosshatch
    Cross,
    /// Diagonal crosshatch
    DiagonalCross,
    /// Small check pattern
    SmallCheck,
    /// Large check pattern
    LargeCheck,
    /// Small grid
    SmallGrid,
    /// Large grid
    LargeGrid,
    /// Dotted grid
    DottedGrid,
    /// Small confetti
    SmallConfetti,
    /// Large confetti
    LargeConfetti,
    /// Horizontal brick
    HorizontalBrick,
    /// Diagonal brick
    DiagonalBrick,
    /// Solid diamond
    SolidDiamond,
    /// Open diamond
    OpenDiamond,
    /// Dotted diamond
    DottedDiamond,
    /// Plaid pattern
    Plaid,
    /// Sphere pattern
    Sphere,
    /// Weave pattern
    Weave,
    /// Divot pattern
    Divot,
    /// Shingle pattern
    Shingle,
    /// Wave pattern
    Wave,
    /// Trellis pattern
    Trellis,
    /// Zig-zag pattern
    ZigZag,
}

impl SlideBackground {
    /// Create a solid color background.
    ///
    /// # Arguments
    /// * `color` - RGB color in hex format (e.g., "FF0000" for red)
    ///
    /// # Examples
    ///
    /// ```rust
    /// use litchi_pptx::{BackgroundColor, SlideBackground};
    ///
    /// let bg = SlideBackground::solid(BackgroundColor::parse("4472C4").unwrap()); // Blue background
    /// ```
    pub fn solid(color: BackgroundColor) -> Self {
        SlideBackground::Solid { color }
    }

    /// Create a linear gradient background.
    ///
    /// # Arguments
    /// * `angle` - Gradient angle in degrees (0-360)
    /// * `stops` - Vector of gradient stops
    ///
    /// # Examples
    ///
    /// ```rust
    /// use litchi_pptx::{BackgroundColor, GradientStop, SlideBackground};
    ///
    /// let stops = vec![
    ///     GradientStop::new(0.0, BackgroundColor::parse("4472C4").unwrap()).unwrap(),
    ///     GradientStop::new(1.0, BackgroundColor::parse("FFFFFF").unwrap()).unwrap(),
    /// ];
    /// let bg = SlideBackground::linear_gradient(90.0, stops);
    /// ```
    #[must_use = "use the validated gradient background"]
    pub fn linear_gradient(angle: f64, stops: Vec<GradientStop>) -> crate::error::Result<Self> {
        if !angle.is_finite() || !(0.0..=360.0).contains(&angle) {
            return Err(crate::error::Error::BackgroundColor(
                BackgroundColorError::InvalidGradientDomain,
            ));
        }
        Ok(SlideBackground::Gradient {
            gradient_type: GradientType::Linear,
            angle: Some(angle),
            stops,
        })
    }

    /// Create a radial gradient background.
    ///
    /// # Arguments
    /// * `stops` - Vector of gradient stops
    #[must_use]
    pub fn radial_gradient(stops: Vec<GradientStop>) -> Self {
        SlideBackground::Gradient {
            gradient_type: GradientType::Radial,
            angle: None,
            stops,
        }
    }

    /// Create a picture background from image data.
    ///
    /// # Arguments
    /// * `image_data` - Image bytes
    /// * `format` - Image format
    /// * `style` - How to display the image
    #[must_use]
    pub fn picture(image_data: Vec<u8>, format: ImageFormat, style: PictureStyle) -> Self {
        SlideBackground::Picture {
            image_data,
            format,
            style,
        }
    }

    /// Create a pattern background.
    ///
    /// # Arguments
    /// * `pattern_type` - Type of pattern
    /// * `fg_color` - Foreground color in hex
    /// * `bg_color` - Background color in hex
    #[must_use]
    pub fn pattern(
        pattern_type: PatternType,
        fg_color: BackgroundColor,
        bg_color: BackgroundColor,
    ) -> Self {
        SlideBackground::Pattern {
            pattern_type,
            fg_color,
            bg_color,
        }
    }

    /// Borrow image data and its format when this is a picture background.
    ///
    /// This is the narrow resource seam used by package writers to publish
    /// the bytes and allocate a relationship without copying the image.
    #[must_use]
    pub fn image_data(&self) -> Option<(&[u8], &ImageFormat)> {
        match self {
            SlideBackground::Picture {
                image_data, format, ..
            } => Some((image_data, format)),
            _ => None,
        }
    }
}
