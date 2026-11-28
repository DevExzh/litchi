//! Typed `OpenDocument` attribute values shared by every ODF family.
//!
//! Attribute values with a closed vocabulary are enums, measurements keep
//! their numeric value and unit, and colors are RGB triples. Parsing happens
//! where XML is read: model fields never carry raw attribute text for these
//! kinds. Each keyword enum offers `as_str`, `parse` (returning `None` for an
//! out-of-vocabulary value), [`FromStr`] (returning [`InvalidValue`]) and
//! [`Display`](fmt::Display) yielding the exact ODF lexical form.
//!
//! Readers treat an out-of-vocabulary or malformed value like an absent
//! attribute, as ODF consumers are expected to ignore invalid attribute
//! values; a document that carries one still opens.

use std::fmt;
use std::str::FromStr;

pub use litchi_core::RGBColor;
pub use litchi_core::metadata::Timestamp;
pub use litchi_core::unit::{Length, LengthUnit};

/// A value that does not belong to the expected ODF datatype or vocabulary.
#[derive(Clone, Debug, PartialEq, Eq, thiserror::Error)]
#[error("invalid {expected} value '{value}'")]
pub struct InvalidValue {
    expected: &'static str,
    value: Box<str>,
}

impl InvalidValue {
    /// Build an error for `value`, which should have been an `expected`.
    #[must_use]
    pub fn new(expected: &'static str, value: &str) -> Self {
        Self {
            expected,
            value: value.into(),
        }
    }

    /// The ODF datatype or attribute that was expected.
    #[must_use]
    pub const fn expected(&self) -> &'static str {
        self.expected
    }

    /// The rejected lexical value.
    #[must_use]
    pub fn value(&self) -> &str {
        &self.value
    }
}

impl From<InvalidValue> for litchi_core::Error {
    fn from(error: InvalidValue) -> Self {
        Self::InvalidFormat(error.to_string())
    }
}

/// Define a closed ODF keyword vocabulary as an enum.
///
/// The generated enum is `Copy`, hashable and `#[non_exhaustive]`, with
/// `as_str`, `parse`, `ALL`, [`FromStr`] and [`Display`](fmt::Display).
#[doc(hidden)]
#[macro_export]
macro_rules! odf_keyword_enum {
    (
        $(#[$meta:meta])*
        $vis:vis enum $name:ident ($expected:literal) {
            $( $(#[$vmeta:meta])* $variant:ident => $lexical:literal ),+ $(,)?
        }
    ) => {
        $(#[$meta])*
        #[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
        #[non_exhaustive]
        $vis enum $name {
            $( $(#[$vmeta])* $variant ),+
        }

        impl $name {
            /// Every value of the vocabulary, in declaration order.
            pub const ALL: &'static [Self] = &[$(Self::$variant),+];

            /// The exact ODF lexical value.
            #[must_use]
            pub const fn as_str(self) -> &'static str {
                match self {
                    $( Self::$variant => $lexical ),+
                }
            }

            /// Parse an exact ODF lexical value; `None` when out of vocabulary.
            #[must_use]
            pub fn parse(value: &str) -> ::core::option::Option<Self> {
                match value {
                    $( $lexical => ::core::option::Option::Some(Self::$variant), )+
                    _ => ::core::option::Option::None,
                }
            }
        }

        impl ::core::str::FromStr for $name {
            type Err = $crate::value::InvalidValue;

            fn from_str(value: &str) -> ::core::result::Result<Self, Self::Err> {
                Self::parse(value).ok_or_else(|| $crate::value::InvalidValue::new($expected, value))
            }
        }

        impl ::core::fmt::Display for $name {
            fn fmt(&self, formatter: &mut ::core::fmt::Formatter<'_>) -> ::core::fmt::Result {
                formatter.write_str(self.as_str())
            }
        }
    };
}

// ============================================================================
// NUMBERS, LENGTHS, PERCENTAGES, ANGLES
// ============================================================================

/// Split an unsigned or signed ODF decimal number from its suffix.
///
/// Accepts `-?([0-9]+(\.[0-9]*)?|\.[0-9]+)` followed by any suffix.
fn split_decimal(text: &str) -> Option<(f64, &str)> {
    let bytes = text.as_bytes();
    let mut index = usize::from(bytes.first() == Some(&b'-'));
    let digits_start = index;
    while bytes.get(index).is_some_and(u8::is_ascii_digit) {
        index += 1;
    }
    let integer_digits = index - digits_start;
    let mut fraction_digits = 0;
    if bytes.get(index) == Some(&b'.') {
        index += 1;
        while bytes.get(index).is_some_and(u8::is_ascii_digit) {
            index += 1;
            fraction_digits += 1;
        }
    }
    if integer_digits == 0 && fraction_digits == 0 {
        return None;
    }
    let (number, suffix) = text.split_at(index);
    let value = number
        .parse::<f64>()
        .ok()
        .filter(|value| value.is_finite())?;
    Some((value, suffix))
}

/// The ODF spelling of a length unit, when ODF allows it.
const fn odf_length_unit(suffix: &str) -> Option<LengthUnit> {
    match suffix.as_bytes() {
        b"cm" => Some(LengthUnit::Centimeter),
        b"mm" => Some(LengthUnit::Millimeter),
        b"in" => Some(LengthUnit::Inch),
        b"pt" => Some(LengthUnit::Point),
        b"pc" => Some(LengthUnit::Pica),
        b"px" => Some(LengthUnit::Pixel),
        _ => None,
    }
}

/// Parse an ODF `length` (`-?decimal(cm|mm|in|pt|pc|px)`).
///
/// # Errors
///
/// Returns [`InvalidValue`] when `text` is not an ODF length.
pub fn parse_length(text: &str) -> Result<Length, InvalidValue> {
    split_decimal(text)
        .and_then(|(value, suffix)| odf_length_unit(suffix).map(|unit| Length::new(value, unit)))
        .ok_or_else(|| InvalidValue::new("ODF length", text))
}

/// Parse an ODF length, treating a malformed value as absent.
#[must_use]
pub fn length_or_none(text: &str) -> Option<Length> {
    parse_length(text).ok()
}

/// A finite ODF percentage such as `50%` or `-12.5%`.
#[derive(Clone, Copy, Debug, PartialEq, PartialOrd)]
pub struct Percent(f64);

impl Percent {
    /// Build a percentage from its numeric value (`50.0` means `50%`).
    ///
    /// # Errors
    ///
    /// Returns [`InvalidValue`] when `value` is not finite.
    pub fn new(value: f64) -> Result<Self, InvalidValue> {
        if value.is_finite() {
            Ok(Self(value))
        } else {
            Err(InvalidValue::new("ODF percent", &value.to_string()))
        }
    }

    /// The numeric value (`50.0` for `50%`).
    #[must_use]
    pub const fn value(self) -> f64 {
        self.0
    }
}

impl FromStr for Percent {
    type Err = InvalidValue;

    fn from_str(text: &str) -> Result<Self, InvalidValue> {
        match split_decimal(text) {
            Some((value, "%")) => Ok(Self(value)),
            _ => Err(InvalidValue::new("ODF percent", text)),
        }
    }
}

impl fmt::Display for Percent {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "{}%", self.0)
    }
}

/// An ODF value that is either a length or a percentage.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum LengthOrPercent {
    /// An absolute length.
    Length(Length),
    /// A percentage of a reference length.
    Percent(Percent),
}

impl FromStr for LengthOrPercent {
    type Err = InvalidValue;

    fn from_str(text: &str) -> Result<Self, InvalidValue> {
        if let Ok(percent) = text.parse() {
            return Ok(Self::Percent(percent));
        }
        parse_length(text)
            .map(Self::Length)
            .map_err(|_| InvalidValue::new("ODF length or percent", text))
    }
}

impl fmt::Display for LengthOrPercent {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Length(length) => length.fmt(formatter),
            Self::Percent(percent) => percent.fmt(formatter),
        }
    }
}

impl From<Length> for LengthOrPercent {
    fn from(length: Length) -> Self {
        Self::Length(length)
    }
}

impl From<Percent> for LengthOrPercent {
    fn from(percent: Percent) -> Self {
        Self::Percent(percent)
    }
}

/// A `fo:line-height` value: `normal`, a length or a percentage.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum LineHeight {
    /// The font's normal line height.
    Normal,
    /// A fixed line height.
    Length(Length),
    /// A proportional line height.
    Percent(Percent),
}

impl FromStr for LineHeight {
    type Err = InvalidValue;

    fn from_str(text: &str) -> Result<Self, InvalidValue> {
        if text == "normal" {
            return Ok(Self::Normal);
        }
        match text.parse::<LengthOrPercent>() {
            Ok(LengthOrPercent::Length(length)) => Ok(Self::Length(length)),
            Ok(LengthOrPercent::Percent(percent)) => Ok(Self::Percent(percent)),
            Err(_) => Err(InvalidValue::new("fo:line-height", text)),
        }
    }
}

impl fmt::Display for LineHeight {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Normal => formatter.write_str("normal"),
            Self::Length(length) => length.fmt(formatter),
            Self::Percent(percent) => percent.fmt(formatter),
        }
    }
}

odf_keyword_enum! {
    /// Unit of an ODF `angle` value.
    pub enum AngleUnit ("ODF angle unit") {
        /// Degrees (`deg`).
        Degree => "deg",
        /// Gradians (`grad`).
        Gradian => "grad",
        /// Radians (`rad`).
        Radian => "rad",
    }
}

/// An ODF `angle`: a number with an optional `deg`, `grad` or `rad` unit.
///
/// A unitless angle is in degrees; the absent unit is kept so that the value
/// is written back the way it was read.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Angle {
    value: f64,
    unit: Option<AngleUnit>,
}

impl Angle {
    /// Build an angle from a finite value and an optional unit.
    ///
    /// # Errors
    ///
    /// Returns [`InvalidValue`] when `value` is not finite.
    pub fn new(value: f64, unit: Option<AngleUnit>) -> Result<Self, InvalidValue> {
        if value.is_finite() {
            Ok(Self { value, unit })
        } else {
            Err(InvalidValue::new("ODF angle", &value.to_string()))
        }
    }

    /// The numeric value in [`Self::unit`].
    #[must_use]
    pub const fn value(self) -> f64 {
        self.value
    }

    /// The explicit unit; `None` means degrees.
    #[must_use]
    pub const fn unit(self) -> Option<AngleUnit> {
        self.unit
    }

    /// The angle converted to degrees.
    #[must_use]
    pub fn degrees(self) -> f64 {
        match self.unit {
            None | Some(AngleUnit::Degree) => self.value,
            Some(AngleUnit::Gradian) => self.value * 0.9,
            Some(AngleUnit::Radian) => self.value.to_degrees(),
        }
    }
}

impl FromStr for Angle {
    type Err = InvalidValue;

    fn from_str(text: &str) -> Result<Self, InvalidValue> {
        let error = || InvalidValue::new("ODF angle", text);
        let (value, suffix) = split_decimal(text).ok_or_else(error)?;
        let unit = if suffix.is_empty() {
            None
        } else {
            Some(AngleUnit::parse(suffix).ok_or_else(error)?)
        };
        Ok(Self { value, unit })
    }
}

impl fmt::Display for Angle {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self.unit {
            Some(unit) => write!(formatter, "{}{unit}", self.value),
            None => write!(formatter, "{}", self.value),
        }
    }
}

// ============================================================================
// DATES AND TIMES
// ============================================================================

/// Parse an XML Schema `dateTime` as used by ODF metadata and tracked changes.
///
/// A value with a zone (`Z` or `±hh:mm`) becomes [`Timestamp::Utc`]; a
/// zone-less value stays [`Timestamp::Unzoned`]. A bare `date` is read as
/// midnight of that day.
///
/// # Errors
///
/// Returns [`InvalidValue`] when `text` is not a `dateTime` or `date`.
pub fn parse_date_time(text: &str) -> Result<Timestamp, InvalidValue> {
    use chrono::{DateTime, NaiveDate, NaiveDateTime, Utc};

    let normalized = text.strip_suffix('Z').map(|base| format!("{base}+00:00"));
    let zoned = normalized.as_deref().unwrap_or(text);
    if let Ok(instant) = DateTime::parse_from_rfc3339(zoned) {
        return Ok(Timestamp::Utc(instant.with_timezone(&Utc)));
    }
    if let Ok(naive) = NaiveDateTime::parse_from_str(text, "%Y-%m-%dT%H:%M:%S%.f") {
        return Ok(Timestamp::Unzoned(naive));
    }
    NaiveDate::parse_from_str(text, "%Y-%m-%d")
        .ok()
        .and_then(|date| date.and_hms_opt(0, 0, 0))
        .map(Timestamp::Unzoned)
        .ok_or_else(|| InvalidValue::new("ODF dateTime", text))
}

/// Format a timestamp as an XML Schema `dateTime`.
///
/// UTC instants use the `Z` suffix; zone-less values keep no zone.
#[must_use]
pub fn format_date_time(timestamp: Timestamp) -> String {
    match timestamp {
        Timestamp::Utc(instant) => instant.to_rfc3339_opts(chrono::SecondsFormat::AutoSi, true),
        Timestamp::Unzoned(naive) => naive.format("%Y-%m-%dT%H:%M:%S%.f").to_string(),
    }
}

// ============================================================================
// COLORS
// ============================================================================

/// Parse an ODF `color` (`#rrggbb`, case-insensitive).
///
/// # Errors
///
/// Returns [`InvalidValue`] when `text` is not exactly `#` and six hex digits.
pub fn parse_color(text: &str) -> Result<RGBColor, InvalidValue> {
    let error = || InvalidValue::new("ODF color", text);
    let hex = text
        .strip_prefix('#')
        .filter(|hex| hex.len() == 6 && hex.bytes().all(|byte| byte.is_ascii_hexdigit()))
        .ok_or_else(error)?;
    let channel = |range: std::ops::Range<usize>| {
        hex.get(range)
            .and_then(|digits| u8::from_str_radix(digits, 16).ok())
            .ok_or_else(error)
    };
    Ok(RGBColor::new(
        channel(0..2)?,
        channel(2..4)?,
        channel(4..6)?,
    ))
}

/// Format a color as an ODF `color` (`#rrggbb`, lowercase).
#[must_use]
pub fn format_color(color: RGBColor) -> String {
    color.to_hex_string()
}

/// A color that may also be `transparent` (`fo:background-color`).
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum ColorOrTransparent {
    /// No color is painted.
    Transparent,
    /// A solid RGB color.
    Rgb(RGBColor),
}

impl FromStr for ColorOrTransparent {
    type Err = InvalidValue;

    fn from_str(text: &str) -> Result<Self, InvalidValue> {
        if text == "transparent" {
            return Ok(Self::Transparent);
        }
        parse_color(text)
            .map(Self::Rgb)
            .map_err(|_| InvalidValue::new("ODF color or transparent", text))
    }
}

impl fmt::Display for ColorOrTransparent {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Transparent => formatter.write_str("transparent"),
            Self::Rgb(color) => formatter.write_str(&color.to_hex_string()),
        }
    }
}

impl From<RGBColor> for ColorOrTransparent {
    fn from(color: RGBColor) -> Self {
        Self::Rgb(color)
    }
}

/// The named line style used by an ODF border declaration.
#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub enum BorderStyle {
    None,
    Solid,
    Dotted,
    Dashed,
    Double,
    Groove,
    Ridge,
    Inset,
    Outset,
    Hidden,
    Unknown(Box<str>),
}

impl BorderStyle {
    #[must_use]
    pub fn as_str(&self) -> &str {
        match self {
            Self::None => "none",
            Self::Solid => "solid",
            Self::Dotted => "dotted",
            Self::Dashed => "dashed",
            Self::Double => "double",
            Self::Groove => "groove",
            Self::Ridge => "ridge",
            Self::Inset => "inset",
            Self::Outset => "outset",
            Self::Hidden => "hidden",
            Self::Unknown(value) => value,
        }
    }
}

/// A border width, retaining named producer values that have no numeric unit.
#[derive(Clone, Debug)]
pub enum BorderWidth {
    Physical { value: Length, lexical: Box<str> },
    Named(Box<str>),
}

impl PartialEq for BorderWidth {
    fn eq(&self, other: &Self) -> bool {
        self.as_str() == other.as_str()
    }
}

impl Eq for BorderWidth {}

impl std::hash::Hash for BorderWidth {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        self.as_str().hash(state);
    }
}

impl BorderWidth {
    #[must_use]
    pub fn as_str(&self) -> &str {
        match self {
            Self::Physical { lexical, .. } | Self::Named(lexical) => lexical,
        }
    }
    #[must_use]
    pub fn physical(&self) -> Option<Length> {
        match self {
            Self::Physical { value, .. } => Some(*value),
            Self::Named(_) => None,
        }
    }
}

/// The parsed semantic components of an `fo:border` value.
#[derive(Clone, Debug)]
pub struct BorderSpec {
    pub width: Option<BorderWidth>,
    pub style: BorderStyle,
    pub color: Option<ColorOrTransparent>,
}

impl PartialEq for BorderSpec {
    fn eq(&self, other: &Self) -> bool {
        self.width == other.width && self.style == other.style && self.color == other.color
    }
}

impl Eq for BorderSpec {}

impl std::hash::Hash for BorderSpec {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        self.width.hash(state);
        self.style.hash(state);
        self.color.hash(state);
    }
}

impl FromStr for BorderSpec {
    type Err = InvalidValue;

    fn from_str(text: &str) -> Result<Self, InvalidValue> {
        if text.len() > 4096 || text.chars().any(char::is_control) {
            return Err(InvalidValue::new("ODF border", text));
        }
        if text == "none" {
            return Ok(Self {
                width: None,
                style: BorderStyle::None,
                color: None,
            });
        }
        let words: Vec<&str> = text.split_ascii_whitespace().collect();
        if words.is_empty() {
            return Err(InvalidValue::new("ODF border", text));
        }
        let style_index = words.iter().position(|word| {
            matches!(
                *word,
                "solid"
                    | "dotted"
                    | "dashed"
                    | "double"
                    | "groove"
                    | "ridge"
                    | "inset"
                    | "outset"
                    | "hidden"
            )
        });
        let Some(style_index) = style_index else {
            return Ok(Self {
                width: None,
                style: BorderStyle::Unknown(text.into()),
                color: None,
            });
        };
        let style = match words[style_index] {
            "solid" => BorderStyle::Solid,
            "dotted" => BorderStyle::Dotted,
            "dashed" => BorderStyle::Dashed,
            "double" => BorderStyle::Double,
            "groove" => BorderStyle::Groove,
            "ridge" => BorderStyle::Ridge,
            "inset" => BorderStyle::Inset,
            "outset" => BorderStyle::Outset,
            "hidden" => BorderStyle::Hidden,
            _ => unreachable!(),
        };
        let width = words.first().and_then(|word| {
            if *word == words[style_index] {
                None
            } else if let Ok(value) = parse_length(word) {
                Some(BorderWidth::Physical {
                    value,
                    lexical: (*word).into(),
                })
            } else {
                Some(BorderWidth::Named((*word).into()))
            }
        });
        let color = words
            .get(style_index + 1)
            .and_then(|word| word.parse().ok());
        Ok(Self {
            width,
            style,
            color,
        })
    }
}

/// Parsed table/paragraph shadow value.
#[derive(Clone, Debug)]
pub enum ShadowSpec {
    None,
    Offset {
        color: RGBColor,
        offset_x: Length,
        offset_y: Length,
    },
    /// A bounded producer-specific shadow spelling retained at the XML boundary.
    Unknown(Box<str>),
}

impl PartialEq for ShadowSpec {
    fn eq(&self, other: &Self) -> bool {
        match (self, other) {
            (Self::None, Self::None) => true,
            (
                Self::Offset {
                    color: a,
                    offset_x: ax,
                    offset_y: ay,
                },
                Self::Offset {
                    color: b,
                    offset_x: bx,
                    offset_y: by,
                },
            ) => a == b && ax == bx && ay == by,
            (Self::Unknown(a), Self::Unknown(b)) => a == b,
            _ => false,
        }
    }
}

impl Eq for ShadowSpec {}

impl FromStr for ShadowSpec {
    type Err = InvalidValue;

    fn from_str(text: &str) -> Result<Self, InvalidValue> {
        if text.len() > 4096 || text.chars().any(char::is_control) {
            return Err(InvalidValue::new("ODF shadow", text));
        }
        if text == "none" {
            return Ok(Self::None);
        }
        let words = text.split_ascii_whitespace().collect::<Vec<_>>();
        let [color, x, y] = words.as_slice() else {
            return Ok(Self::Unknown(text.into()));
        };
        let (Ok(color), Ok(offset_x), Ok(offset_y)) =
            (parse_color(color), parse_length(x), parse_length(y))
        else {
            return Ok(Self::Unknown(text.into()));
        };
        Ok(Self::Offset {
            color,
            offset_x,
            offset_y,
        })
    }
}

// ============================================================================
// XLINK
// ============================================================================

odf_keyword_enum! {
    /// `xlink:type`; ODF only uses simple links.
    pub enum XLinkType ("xlink:type") {
        /// A simple link.
        Simple => "simple",
    }
}

odf_keyword_enum! {
    /// `xlink:show`: how a linked resource is presented.
    pub enum XLinkShow ("xlink:show") {
        /// Open the target in a new window or frame.
        New => "new",
        /// Replace the current window or frame.
        Replace => "replace",
        /// Embed the target in place.
        Embed => "embed",
        /// Behavior described by other markup.
        Other => "other",
        /// No behavior is specified.
        None => "none",
    }
}

odf_keyword_enum! {
    /// `xlink:actuate`: when a linked resource is traversed.
    pub enum XLinkActuate ("xlink:actuate") {
        /// When the containing resource loads.
        OnLoad => "onLoad",
        /// On an explicit user request.
        OnRequest => "onRequest",
        /// Behavior described by other markup.
        Other => "other",
        /// No behavior is specified.
        None => "none",
    }
}

// ============================================================================
// LAYOUT AND POSITIONING
// ============================================================================

odf_keyword_enum! {
    /// `text:anchor-type`: what a frame or shape is anchored to.
    pub enum AnchorType ("text:anchor-type") {
        /// Anchored to a page.
        Page => "page",
        /// Anchored to the enclosing frame.
        Frame => "frame",
        /// Anchored to a paragraph.
        Paragraph => "paragraph",
        /// Anchored to a character position.
        Char => "char",
        /// Positioned inline as a character.
        AsChar => "as-char",
    }
}

odf_keyword_enum! {
    /// `fo:text-align`: paragraph alignment.
    pub enum TextAlign ("fo:text-align") {
        /// Start of the writing direction.
        Start => "start",
        /// End of the writing direction.
        End => "end",
        /// Left edge.
        Left => "left",
        /// Right edge.
        Right => "right",
        /// Centered.
        Center => "center",
        /// Justified.
        Justify => "justify",
    }
}

odf_keyword_enum! {
    /// `style:type` of a `style:tab-stop`.
    pub enum TabStopType ("style:type") {
        /// Text starts at the tab position.
        Left => "left",
        /// Text is centered on the tab position.
        Center => "center",
        /// Text ends at the tab position.
        Right => "right",
        /// Text is aligned on a character at the tab position.
        Char => "char",
    }
}

odf_keyword_enum! {
    /// ODF line style (`style:leader-style`, `style:text-underline-style`, ...).
    pub enum LineStyle ("ODF line style") {
        /// No line.
        None => "none",
        /// A solid line.
        Solid => "solid",
        /// A dotted line.
        Dotted => "dotted",
        /// A dashed line.
        Dash => "dash",
        /// A long-dashed line.
        LongDash => "long-dash",
        /// Alternating dots and dashes.
        DotDash => "dot-dash",
        /// Two dots then a dash.
        DotDotDash => "dot-dot-dash",
        /// A wavy line.
        Wave => "wave",
    }
}

odf_keyword_enum! {
    /// `style:vertical-pos`: vertical placement of a frame.
    pub enum VerticalPos ("style:vertical-pos") {
        /// Top of the reference area.
        Top => "top",
        /// Middle of the reference area.
        Middle => "middle",
        /// Bottom of the reference area.
        Bottom => "bottom",
        /// An explicit offset from the top (`svg:y`).
        FromTop => "from-top",
        /// Below the anchor character.
        Below => "below",
    }
}

odf_keyword_enum! {
    /// `style:vertical-rel`: reference area for the vertical position.
    pub enum VerticalRel ("style:vertical-rel") {
        /// The page.
        Page => "page",
        /// The page content area.
        PageContent => "page-content",
        /// The enclosing frame.
        Frame => "frame",
        /// The enclosing frame's content area.
        FrameContent => "frame-content",
        /// The paragraph.
        Paragraph => "paragraph",
        /// The paragraph content area.
        ParagraphContent => "paragraph-content",
        /// The anchor character.
        Char => "char",
        /// The line containing the anchor.
        Line => "line",
        /// The baseline of the line.
        Baseline => "baseline",
        /// The text of the line.
        Text => "text",
    }
}

odf_keyword_enum! {
    /// `style:horizontal-pos`: horizontal placement of a frame.
    pub enum HorizontalPos ("style:horizontal-pos") {
        /// Left edge.
        Left => "left",
        /// Centered.
        Center => "center",
        /// Right edge.
        Right => "right",
        /// An explicit offset from the left (`svg:x`).
        FromLeft => "from-left",
        /// Inside edge on mirrored pages.
        Inside => "inside",
        /// Outside edge on mirrored pages.
        Outside => "outside",
        /// An explicit offset from the inside edge.
        FromInside => "from-inside",
    }
}

odf_keyword_enum! {
    /// `style:horizontal-rel`: reference area for the horizontal position.
    pub enum HorizontalRel ("style:horizontal-rel") {
        /// The page.
        Page => "page",
        /// The page content area.
        PageContent => "page-content",
        /// The page's start margin.
        PageStartMargin => "page-start-margin",
        /// The page's end margin.
        PageEndMargin => "page-end-margin",
        /// The enclosing frame.
        Frame => "frame",
        /// The enclosing frame's content area.
        FrameContent => "frame-content",
        /// The frame's start margin.
        FrameStartMargin => "frame-start-margin",
        /// The frame's end margin.
        FrameEndMargin => "frame-end-margin",
        /// The paragraph.
        Paragraph => "paragraph",
        /// The paragraph content area.
        ParagraphContent => "paragraph-content",
        /// The paragraph's start margin.
        ParagraphStartMargin => "paragraph-start-margin",
        /// The paragraph's end margin.
        ParagraphEndMargin => "paragraph-end-margin",
        /// The anchor character.
        Char => "char",
    }
}

odf_keyword_enum! {
    /// Vertical alignment keyword used by cells and text boxes.
    pub enum VerticalAlign ("vertical alignment") {
        /// Top.
        Top => "top",
        /// Middle.
        Middle => "middle",
        /// Bottom.
        Bottom => "bottom",
        /// Determined by the content.
        Automatic => "automatic",
        /// Justified.
        Justify => "justify",
    }
}

odf_keyword_enum! {
    /// Horizontal part of a background-image `style:position`.
    pub enum HorizontalBackgroundPosition ("horizontal background position") {
        /// Left edge.
        Left => "left",
        /// Centered.
        Center => "center",
        /// Right edge.
        Right => "right",
    }
}

odf_keyword_enum! {
    /// Vertical part of a background-image `style:position`.
    pub enum VerticalBackgroundPosition ("vertical background position") {
        /// Top edge.
        Top => "top",
        /// Centered.
        Center => "center",
        /// Bottom edge.
        Bottom => "bottom",
    }
}

/// A background-image `style:position`: one keyword or a horizontal and
/// vertical pair, written as declared.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum BackgroundPosition {
    /// `left`.
    Left,
    /// `center`.
    Center,
    /// `right`.
    Right,
    /// `top`.
    Top,
    /// `bottom`.
    Bottom,
    /// A horizontal and a vertical keyword, in either order when read and
    /// written horizontal first.
    Pair(HorizontalBackgroundPosition, VerticalBackgroundPosition),
}

impl FromStr for BackgroundPosition {
    type Err = InvalidValue;

    fn from_str(text: &str) -> Result<Self, InvalidValue> {
        let mut words = text.split_ascii_whitespace();
        let position = match (words.next(), words.next(), words.next()) {
            (Some("left"), None, None) => Some(Self::Left),
            (Some("center"), None, None) => Some(Self::Center),
            (Some("right"), None, None) => Some(Self::Right),
            (Some("top"), None, None) => Some(Self::Top),
            (Some("bottom"), None, None) => Some(Self::Bottom),
            (Some(first), Some(second), None) => HorizontalBackgroundPosition::parse(first)
                .zip(VerticalBackgroundPosition::parse(second))
                .or_else(|| {
                    HorizontalBackgroundPosition::parse(second)
                        .zip(VerticalBackgroundPosition::parse(first))
                })
                .map(|(horizontal, vertical)| Self::Pair(horizontal, vertical)),
            _ => None,
        };
        position.ok_or_else(|| InvalidValue::new("style:position", text))
    }
}

impl fmt::Display for BackgroundPosition {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Left => formatter.write_str("left"),
            Self::Center => formatter.write_str("center"),
            Self::Right => formatter.write_str("right"),
            Self::Top => formatter.write_str("top"),
            Self::Bottom => formatter.write_str("bottom"),
            Self::Pair(horizontal, vertical) => write!(formatter, "{horizontal} {vertical}"),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn lengths_require_an_odf_unit() {
        let length = parse_length("2.5cm").unwrap();
        assert_eq!(length.unit(), LengthUnit::Centimeter);
        assert!((length.value() - 2.5).abs() < f64::EPSILON);
        assert_eq!(parse_length("-.5in").unwrap().to_string(), "-0.5in");
        assert_eq!(parse_length("10pt").unwrap().to_string(), "10pt");
        for invalid in [
            "", "cm", "2.5", "2.5km", "2.5 cm", "1.2.3cm", "--1cm", "50%",
        ] {
            assert!(parse_length(invalid).is_err(), "{invalid}");
        }
        assert!(length_or_none("garbage").is_none());
    }

    #[test]
    fn percentages_and_line_heights() {
        assert!((("50%".parse::<Percent>()).unwrap().value() - 50.0).abs() < f64::EPSILON);
        assert!("50".parse::<Percent>().is_err());
        assert_eq!(
            "115%".parse::<LineHeight>().unwrap().to_string(),
            "115%".to_owned()
        );
        assert_eq!("normal".parse::<LineHeight>().unwrap(), LineHeight::Normal);
        assert!(matches!(
            "12pt".parse::<LengthOrPercent>().unwrap(),
            LengthOrPercent::Length(_)
        ));
        assert!("auto".parse::<LineHeight>().is_err());
    }

    #[test]
    fn angles_keep_their_unit() {
        let angle = "90".parse::<Angle>().unwrap();
        assert_eq!(angle.unit(), None);
        assert_eq!(angle.to_string(), "90");
        let grad = "100grad".parse::<Angle>().unwrap();
        assert!((grad.degrees() - 90.0).abs() < 1e-9);
        assert_eq!(grad.to_string(), "100grad");
        assert!("90turn".parse::<Angle>().is_err());
    }

    #[test]
    fn date_times_keep_their_zone() {
        let zoned = parse_date_time("2024-01-15T10:30:00Z").unwrap();
        assert!(matches!(zoned, Timestamp::Utc(_)));
        assert_eq!(format_date_time(zoned), "2024-01-15T10:30:00Z");
        let offset = parse_date_time("2024-01-15T10:30:00+02:00").unwrap();
        assert_eq!(format_date_time(offset), "2024-01-15T08:30:00Z");
        let local = parse_date_time("2024-01-15T10:30:00.5").unwrap();
        assert!(matches!(local, Timestamp::Unzoned(_)));
        assert_eq!(format_date_time(local), "2024-01-15T10:30:00.500");
        assert!(parse_date_time("2024-01-15").is_ok());
        assert!(parse_date_time("yesterday").is_err());
    }

    #[test]
    fn colors_are_strict_hex() {
        assert_eq!(parse_color("#FF8000").unwrap(), RGBColor::new(255, 128, 0));
        assert_eq!(format_color(RGBColor::new(255, 128, 0)), "#ff8000");
        for invalid in ["FF8000", "#f80", "red", "#gg0000"] {
            assert!(parse_color(invalid).is_err(), "{invalid}");
        }
        assert_eq!(
            "transparent".parse::<ColorOrTransparent>().unwrap(),
            ColorOrTransparent::Transparent
        );
    }

    #[test]
    fn background_positions_accept_either_order() {
        let pair = "top left".parse::<BackgroundPosition>().unwrap();
        assert_eq!(
            pair,
            BackgroundPosition::Pair(
                HorizontalBackgroundPosition::Left,
                VerticalBackgroundPosition::Top
            )
        );
        assert_eq!(pair.to_string(), "left top");
        assert_eq!("center".parse(), Ok(BackgroundPosition::Center));
        assert!("left right".parse::<BackgroundPosition>().is_err());
    }

    #[test]
    fn keyword_enums_round_trip() {
        for value in AnchorType::ALL {
            assert_eq!(AnchorType::parse(value.as_str()), Some(*value));
        }
        assert_eq!(
            XLinkActuate::parse("onRequest"),
            Some(XLinkActuate::OnRequest)
        );
        assert_eq!(XLinkShow::parse("bogus"), None);
        let error = "bogus".parse::<TextAlign>().unwrap_err();
        assert_eq!(error.expected(), "fo:text-align");
        assert_eq!(error.value(), "bogus");
    }
}
