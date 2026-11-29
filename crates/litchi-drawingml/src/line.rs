//! Shared `DrawingML` line vocabulary.

use std::fmt;
use std::str::FromStr;

/// A preset line dash (`ST_PresetLineDashVal`, `a:prstDash/@val`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PresetDash {
    /// `solid`
    Solid,
    /// `dot`
    Dot,
    /// `dash`
    Dash,
    /// `lgDash`
    LargeDash,
    /// `dashDot`
    DashDot,
    /// `lgDashDot`
    LargeDashDot,
    /// `lgDashDotDot`
    LargeDashDotDot,
    /// `sysDash`
    SystemDash,
    /// `sysDot`
    SystemDot,
    /// `sysDashDot`
    SystemDashDot,
    /// `sysDashDotDot`
    SystemDashDotDot,
}

impl PresetDash {
    /// Every preset, in schema order.
    pub const ALL: [Self; 11] = [
        Self::Solid,
        Self::Dot,
        Self::Dash,
        Self::LargeDash,
        Self::DashDot,
        Self::LargeDashDot,
        Self::LargeDashDotDot,
        Self::SystemDash,
        Self::SystemDot,
        Self::SystemDashDot,
        Self::SystemDashDotDot,
    ];

    /// Return the exact schema token.
    #[must_use]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Solid => "solid",
            Self::Dot => "dot",
            Self::Dash => "dash",
            Self::LargeDash => "lgDash",
            Self::DashDot => "dashDot",
            Self::LargeDashDot => "lgDashDot",
            Self::LargeDashDotDot => "lgDashDotDot",
            Self::SystemDash => "sysDash",
            Self::SystemDot => "sysDot",
            Self::SystemDashDot => "sysDashDot",
            Self::SystemDashDotDot => "sysDashDotDot",
        }
    }

    /// Match a schema token exactly.
    #[must_use]
    pub fn from_token(value: &str) -> Option<Self> {
        Self::ALL.into_iter().find(|dash| dash.as_str() == value)
    }

    /// Match a schema token ignoring ASCII case.
    #[must_use]
    pub fn from_token_ignore_case(value: &str) -> Option<Self> {
        Self::ALL
            .into_iter()
            .find(|dash| dash.as_str().eq_ignore_ascii_case(value))
    }
}

impl fmt::Display for PresetDash {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(self.as_str())
    }
}

/// A token outside `ST_PresetLineDashVal`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct ParsePresetDashError;

impl fmt::Display for ParsePresetDashError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("not a DrawingML preset line dash")
    }
}

impl std::error::Error for ParsePresetDashError {}

impl FromStr for PresetDash {
    type Err = ParsePresetDashError;

    fn from_str(value: &str) -> Result<Self, Self::Err> {
        Self::from_token(value).ok_or(ParsePresetDashError)
    }
}
