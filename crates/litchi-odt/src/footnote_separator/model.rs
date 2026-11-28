//! Semantic values and lexical validation for ODF footnote separators.

use litchi_core::{Error, Result};
use std::{fmt, hash::Hash, str::FromStr};

use super::{MAX_VALUE_BYTES, invalid};

/// ODF units accepted by a footnote separator length.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub enum LengthUnit {
    Cm,
    Mm,
    In,
    Pt,
    Pc,
    Px,
}

impl LengthUnit {
    const fn suffix(self) -> &'static str {
        match self {
            Self::Cm => "cm",
            Self::Mm => "mm",
            Self::In => "in",
            Self::Pt => "pt",
            Self::Pc => "pc",
            Self::Px => "px",
        }
    }
}

/// ODF length value used by a footnote separator.
#[derive(Clone, Copy, Debug, PartialOrd)]
pub struct Length {
    value: f64,
    unit: LengthUnit,
}

impl PartialEq for Length {
    fn eq(&self, other: &Self) -> bool {
        self.value.to_bits() == other.value.to_bits() && self.unit == other.unit
    }
}

impl Eq for Length {}

impl Hash for Length {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        self.value.to_bits().hash(state);
        self.unit.hash(state);
    }
}

impl Length {
    pub fn new(value: impl Into<String>) -> Result<Self> {
        let value = value.into();
        let (value, unit) = parse_measure(&value, false)?;
        Ok(Self { value, unit })
    }

    pub fn value(self) -> f64 {
        self.value
    }

    pub fn unit(self) -> LengthUnit {
        self.unit
    }

    pub fn as_str(self) -> String {
        self.to_string()
    }
}

impl fmt::Display for Length {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "{}{}", self.value, self.unit.suffix())
    }
}

impl FromStr for Length {
    type Err = Error;

    fn from_str(value: &str) -> Result<Self> {
        Self::new(value)
    }
}

/// ODF `percent` value used by `style:rel-width`.
#[derive(Clone, Copy, Debug, PartialOrd)]
pub struct Percent(f64);

impl PartialEq for Percent {
    fn eq(&self, other: &Self) -> bool {
        self.0.to_bits() == other.0.to_bits()
    }
}

impl Eq for Percent {}

impl Hash for Percent {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        self.0.to_bits().hash(state);
    }
}

impl Percent {
    pub fn new(value: impl Into<String>) -> Result<Self> {
        let value = value.into();
        let (value, _) = parse_measure(&value, true)?;
        Ok(Self(value))
    }

    pub fn value(self) -> f64 {
        self.0
    }

    pub fn as_str(self) -> String {
        self.to_string()
    }
}

impl fmt::Display for Percent {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "{}%", self.0)
    }
}

impl FromStr for Percent {
    type Err = Error;

    fn from_str(value: &str) -> Result<Self> {
        Self::new(value)
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum LineStyle {
    None,
    Solid,
    Dotted,
    Dash,
    LongDash,
    DotDash,
    DotDotDash,
    Wave,
}

impl LineStyle {
    pub(super) fn parse(value: &str) -> Result<Self> {
        match value {
            "none" => Ok(Self::None),
            "solid" => Ok(Self::Solid),
            "dotted" => Ok(Self::Dotted),
            "dash" => Ok(Self::Dash),
            "long-dash" => Ok(Self::LongDash),
            "dot-dash" => Ok(Self::DotDash),
            "dot-dot-dash" => Ok(Self::DotDotDash),
            "wave" => Ok(Self::Wave),
            _ => invalid(format!("invalid style:line-style '{value}'")),
        }
    }

    pub(super) const fn as_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Solid => "solid",
            Self::Dotted => "dotted",
            Self::Dash => "dash",
            Self::LongDash => "long-dash",
            Self::DotDash => "dot-dash",
            Self::DotDotDash => "dot-dot-dash",
            Self::Wave => "wave",
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum Adjustment {
    Left,
    Center,
    Right,
}

impl Adjustment {
    pub(super) fn parse(value: &str) -> Result<Self> {
        match value {
            "left" => Ok(Self::Left),
            "center" => Ok(Self::Center),
            "right" => Ok(Self::Right),
            _ => invalid(format!("invalid style:adjustment '{value}'")),
        }
    }

    pub(super) const fn as_str(self) -> &'static str {
        match self {
            Self::Left => "left",
            Self::Center => "center",
            Self::Right => "right",
        }
    }
}

/// One optional footnote-separator rule in `style:page-layout-properties`.
#[derive(Clone, Debug, Default, PartialEq, Eq, Hash)]
pub struct Separator {
    pub width: Option<Length>,
    pub relative_width: Option<Percent>,
    pub color: Option<(u8, u8, u8)>,
    pub line_style: Option<LineStyle>,
    pub adjustment: Option<Adjustment>,
    pub distance_before: Option<Length>,
    pub distance_after: Option<Length>,
}

impl Separator {
    pub fn validate(&self) -> Result<()> {
        for value in [&self.width, &self.distance_before, &self.distance_after]
            .into_iter()
            .flatten()
        {
            validate_measure(&value.as_str(), false)?;
        }
        if let Some(value) = &self.relative_width {
            validate_measure(&value.as_str(), true)?;
        }
        Ok(())
    }
}

fn validate_measure(value: &str, percent: bool) -> Result<()> {
    parse_measure(value, percent).map(|_| ())
}

fn parse_measure(value: &str, percent: bool) -> Result<(f64, LengthUnit)> {
    if value.is_empty() || value.len() > MAX_VALUE_BYTES {
        return invalid("invalid ODF measure");
    }
    let (number, unit) = if percent {
        value
            .strip_suffix('%')
            .map(|number| (number, LengthUnit::Cm))
            .ok_or_else(|| Error::InvalidFormat(format!("invalid ODF percent '{value}'")))?
    } else {
        let (suffix, unit) = [
            ("cm", LengthUnit::Cm),
            ("mm", LengthUnit::Mm),
            ("in", LengthUnit::In),
            ("pt", LengthUnit::Pt),
            ("pc", LengthUnit::Pc),
            ("px", LengthUnit::Px),
        ]
            .into_iter()
            .find(|(unit, _)| value.ends_with(unit))
            .ok_or_else(|| Error::InvalidFormat(format!("invalid ODF length '{value}'")))?;
        (&value[..value.len() - suffix.len()], unit)
    };
    let number = number.strip_prefix('-').unwrap_or(number);
    let mut parts = number.split('.');
    let whole = parts.next().unwrap_or_default();
    let fraction = parts.next();
    let valid = parts.next().is_none()
        && whole.bytes().all(|byte| byte.is_ascii_digit())
        && match fraction {
            Some(fraction) => !whole.is_empty() || !fraction.is_empty(),
            None => !whole.is_empty(),
        }
        && fraction.is_none_or(|fraction| fraction.bytes().all(|byte| byte.is_ascii_digit()));
    if !valid {
        return invalid(if percent {
            format!("invalid ODF percent '{value}'")
        } else {
            format!("invalid ODF length '{value}'")
        });
    }
    let numeric = number
        .parse::<f64>()
        .map_err(|_| Error::InvalidFormat(format!("invalid ODF measure '{value}'")))?;
    if !numeric.is_finite() {
        return invalid("invalid ODF measure");
    }
    Ok((numeric, unit))
}
