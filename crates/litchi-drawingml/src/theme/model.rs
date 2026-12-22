//! Contextual theme values.

use crate::color::Rgb;
use crate::{Error, Result};

const MAX_NAME_CHARS: usize = 256;
pub(crate) const MAX_SCRIPT_COUNT: usize = 64;
const MAX_SCRIPT_CHARS: usize = 16;
const MAX_UNKNOWN_SYSTEM_TOKEN_CHARS: usize = 256;

/// A script binding from a theme font face. New bindings use alphanumeric
/// codes. Existing theme parts can contain unrecognized string values.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct ScriptCode(String);

impl ScriptCode {
    /// Construct a bounded alphanumeric script code.
    ///
    /// # Errors
    ///
    /// Returns an error when the code is empty, too long, or contains a
    /// non-alphanumeric byte.
    pub fn new(value: impl Into<String>) -> Result<Self> {
        let value = value.into();
        if value.is_empty()
            || value.chars().count() > MAX_SCRIPT_CHARS
            || !value.bytes().all(|byte| byte.is_ascii_alphanumeric())
        {
            return Err(invalid("theme script code is invalid"));
        }
        Ok(Self(value))
    }

    pub(super) fn from_source(value: String) -> Result<Self> {
        validate_label("theme script", &value)?;
        Ok(Self(value))
    }

    /// Return the original script code.
    #[must_use]
    pub fn as_str(&self) -> &str {
        &self.0
    }
}

/// One of the twelve `DrawingML` color slots.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Slot {
    Dark1,
    Light1,
    Dark2,
    Light2,
    Accent1,
    Accent2,
    Accent3,
    Accent4,
    Accent5,
    Accent6,
    Hyperlink,
    FollowedHyperlink,
}

impl Slot {
    pub const ALL: [Self; 12] = [
        Self::Dark1,
        Self::Light1,
        Self::Dark2,
        Self::Light2,
        Self::Accent1,
        Self::Accent2,
        Self::Accent3,
        Self::Accent4,
        Self::Accent5,
        Self::Accent6,
        Self::Hyperlink,
        Self::FollowedHyperlink,
    ];

    #[must_use]
    pub const fn token(self) -> &'static str {
        match self {
            Self::Dark1 => "dk1",
            Self::Light1 => "lt1",
            Self::Dark2 => "dk2",
            Self::Light2 => "lt2",
            Self::Accent1 => "accent1",
            Self::Accent2 => "accent2",
            Self::Accent3 => "accent3",
            Self::Accent4 => "accent4",
            Self::Accent5 => "accent5",
            Self::Accent6 => "accent6",
            Self::Hyperlink => "hlink",
            Self::FollowedHyperlink => "folHlink",
        }
    }

    #[must_use]
    pub fn from_token(token: &str) -> Option<Self> {
        Self::ALL.into_iter().find(|slot| slot.token() == token)
    }
}

/// A `DrawingML` system-color token.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum System {
    ActiveBorder,
    ActiveCaption,
    AppWorkspace,
    Background,
    ButtonFace,
    ButtonHighlight,
    ButtonShadow,
    ButtonText,
    CaptionText,
    GradientActiveCaption,
    GradientInactiveCaption,
    GrayText,
    Highlight,
    HighlightText,
    HotLight,
    InactiveBorder,
    InactiveCaption,
    InactiveCaptionText,
    InfoBackground,
    InfoText,
    Menu,
    MenuBar,
    MenuHighlight,
    MenuText,
    ScrollBar,
    ThreeDDarkShadow,
    ThreeDLight,
    Window,
    WindowFrame,
    WindowText,
}

impl System {
    /// Every value admitted by DrawingML `ST_SystemColorVal`.
    pub const ALL: [Self; 30] = [
        Self::ScrollBar,
        Self::Background,
        Self::ActiveCaption,
        Self::InactiveCaption,
        Self::Menu,
        Self::Window,
        Self::WindowFrame,
        Self::MenuText,
        Self::WindowText,
        Self::CaptionText,
        Self::ActiveBorder,
        Self::InactiveBorder,
        Self::AppWorkspace,
        Self::Highlight,
        Self::HighlightText,
        Self::ButtonFace,
        Self::ButtonShadow,
        Self::GrayText,
        Self::ButtonText,
        Self::InactiveCaptionText,
        Self::ButtonHighlight,
        Self::ThreeDDarkShadow,
        Self::ThreeDLight,
        Self::InfoText,
        Self::InfoBackground,
        Self::HotLight,
        Self::GradientActiveCaption,
        Self::GradientInactiveCaption,
        Self::MenuHighlight,
        Self::MenuBar,
    ];

    #[must_use]
    pub const fn token(self) -> &'static str {
        match self {
            Self::ActiveBorder => "activeBorder",
            Self::ActiveCaption => "activeCaption",
            Self::AppWorkspace => "appWorkspace",
            Self::Background => "background",
            Self::ButtonFace => "btnFace",
            Self::ButtonHighlight => "btnHighlight",
            Self::ButtonShadow => "btnShadow",
            Self::ButtonText => "btnText",
            Self::CaptionText => "captionText",
            Self::GradientActiveCaption => "gradientActiveCaption",
            Self::GradientInactiveCaption => "gradientInactiveCaption",
            Self::GrayText => "grayText",
            Self::Highlight => "highlight",
            Self::HighlightText => "highlightText",
            Self::HotLight => "hotLight",
            Self::InactiveBorder => "inactiveBorder",
            Self::InactiveCaption => "inactiveCaption",
            Self::InactiveCaptionText => "inactiveCaptionText",
            Self::InfoBackground => "infoBk",
            Self::InfoText => "infoText",
            Self::Menu => "menu",
            Self::MenuBar => "menuBar",
            Self::MenuHighlight => "menuHighlight",
            Self::MenuText => "menuText",
            Self::ScrollBar => "scrollBar",
            Self::ThreeDDarkShadow => "3dDkShadow",
            Self::ThreeDLight => "3dLight",
            Self::Window => "window",
            Self::WindowFrame => "windowFrame",
            Self::WindowText => "windowText",
        }
    }

    #[must_use]
    pub fn from_token(token: &str) -> Option<Self> {
        Some(match token {
            "activeBorder" => Self::ActiveBorder,
            "activeCaption" => Self::ActiveCaption,
            "appWorkspace" => Self::AppWorkspace,
            "background" => Self::Background,
            "btnFace" => Self::ButtonFace,
            "btnHighlight" => Self::ButtonHighlight,
            "btnShadow" => Self::ButtonShadow,
            "btnText" => Self::ButtonText,
            "captionText" => Self::CaptionText,
            "gradientActiveCaption" => Self::GradientActiveCaption,
            "gradientInactiveCaption" => Self::GradientInactiveCaption,
            "grayText" => Self::GrayText,
            "highlight" => Self::Highlight,
            "highlightText" => Self::HighlightText,
            "hotLight" => Self::HotLight,
            "inactiveBorder" => Self::InactiveBorder,
            "inactiveCaption" => Self::InactiveCaption,
            "inactiveCaptionText" => Self::InactiveCaptionText,
            "infoBk" => Self::InfoBackground,
            "infoText" => Self::InfoText,
            "menu" => Self::Menu,
            "menuBar" => Self::MenuBar,
            "menuHighlight" => Self::MenuHighlight,
            "menuText" => Self::MenuText,
            "scrollBar" => Self::ScrollBar,
            "3dDkShadow" => Self::ThreeDDarkShadow,
            "3dLight" => Self::ThreeDLight,
            "window" => Self::Window,
            "windowFrame" => Self::WindowFrame,
            "windowText" => Self::WindowText,
            _ => return None,
        })
    }
}

/// A bounded system-color token that this version of DrawingML does not know.
///
/// The wire vocabulary is extensible in practice. Keeping an unknown token in
/// this wrapper lets a package be read and written without turning it into an
/// untyped string in the public color model.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct UnknownSystemColor(String);

impl UnknownSystemColor {
    /// Construct an unknown system-color token.
    ///
    /// # Errors
    ///
    /// Returns an error when the token is empty, too long, or contains a
    /// character that XML 1.0 cannot carry.
    pub fn new(value: impl Into<String>) -> Result<Self> {
        let value = value.into();
        if value.is_empty() || value.chars().count() > MAX_UNKNOWN_SYSTEM_TOKEN_CHARS {
            return Err(invalid("unknown system color token is empty or too long"));
        }
        validate_xml_text("unknown system color token", &value)?;
        Ok(Self(value))
    }

    /// Return the original wire token.
    #[must_use]
    pub fn token(&self) -> &str {
        &self.0
    }
}

/// A color value stored in a palette slot.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Color {
    /// An sRGB color.
    Rgb(Rgb),
    /// A known DrawingML system color.
    System { kind: System, last: Option<Rgb> },
    /// A system color token introduced by a newer producer.
    UnknownSystem {
        /// The preserved unknown token.
        kind: UnknownSystemColor,
        /// Optional fallback sRGB color.
        last: Option<Rgb>,
    },
}

impl Color {
    /// The stored RGB value or the last computed colour of a system slot.
    #[must_use]
    pub const fn effective_rgb(&self) -> Option<Rgb> {
        match self {
            Self::Rgb(rgb) => Some(*rgb),
            Self::System { last, .. } | Self::UnknownSystem { last, .. } => *last,
        }
    }

    /// # Errors
    ///
    /// Returns an error when input violates DrawingML constraints, exceeds a configured
    /// bound, or an underlying XML, MCE, I/O, or formatting operation fails.
    pub fn rgb(value: &str) -> Result<Self> {
        Ok(Self::Rgb(Rgb::parse(value)?))
    }

    /// # Errors
    ///
    /// Returns an error when input violates DrawingML constraints, exceeds a configured
    /// bound, or an underlying XML, MCE, I/O, or formatting operation fails.
    pub fn system(kind: System, last: Option<&str>) -> Result<Self> {
        Ok(Self::System {
            kind,
            last: last.map(Rgb::parse).transpose()?,
        })
    }

    /// Construct a known or unknown system color from its wire token.
    ///
    /// Unknown tokens are retained in a bounded typed wrapper so callers can
    /// safely round-trip files produced by newer applications.
    pub fn system_token(value: &str, last: Option<&str>) -> Result<Self> {
        let last = last.map(Rgb::parse).transpose()?;
        match System::from_token(value) {
            Some(kind) => Ok(Self::System { kind, last }),
            None => Ok(Self::UnknownSystem {
                kind: UnknownSystemColor::new(value)?,
                last,
            }),
        }
    }
}

/// The complete twelve-slot color palette.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Palette {
    name: String,
    values: Vec<(Slot, Color)>,
}

impl Palette {
    pub fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            values: Vec::with_capacity(Slot::ALL.len()),
        }
    }

    #[must_use]
    pub fn with(mut self, slot: Slot, color: Color) -> Self {
        if let Some(existing) = self.values.iter_mut().find(|(current, _)| *current == slot) {
            existing.1 = color;
        } else {
            self.values.push((slot, color));
        }
        self
    }

    #[inline]
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    #[inline]
    #[must_use]
    pub fn color(&self, slot: Slot) -> Option<&Color> {
        self.values
            .iter()
            .find(|(current, _)| *current == slot)
            .map(|(_, color)| color)
    }

    pub(crate) fn values(&self) -> &[(Slot, Color)] {
        &self.values
    }
}

/// One script-specific typeface.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Script {
    pub code: ScriptCode,
    pub typeface: String,
}

/// Major or minor font face in a font set.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Face {
    pub latin: String,
    pub east_asian: String,
    pub complex_script: String,
    pub scripts: Vec<Script>,
}

impl Face {
    pub fn new(latin: impl Into<String>) -> Self {
        Self {
            latin: latin.into(),
            east_asian: String::new(),
            complex_script: String::new(),
            scripts: Vec::new(),
        }
    }

    pub fn east_asian(mut self, typeface: impl Into<String>) -> Self {
        self.east_asian = typeface.into();
        self
    }

    pub fn complex_script(mut self, typeface: impl Into<String>) -> Self {
        self.complex_script = typeface.into();
        self
    }

    pub fn script(mut self, code: impl Into<String>, typeface: impl Into<String>) -> Result<Self> {
        self.scripts.push(Script {
            code: ScriptCode::new(code)?,
            typeface: typeface.into(),
        });
        Ok(self)
    }
}

/// Major and minor font faces.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FontSet {
    name: String,
    major: Face,
    minor: Face,
}

impl FontSet {
    pub fn new(name: impl Into<String>, major: Face, minor: Face) -> Self {
        Self {
            name: name.into(),
            major,
            minor,
        }
    }

    #[inline]
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    #[inline]
    #[must_use]
    pub fn major(&self) -> &Face {
        &self.major
    }

    #[inline]
    #[must_use]
    pub fn minor(&self) -> &Face {
        &self.minor
    }
}

/// A parsed `DrawingML` theme document.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Theme {
    pub name: String,
    pub colors: Palette,
    pub fonts: FontSet,
}

/// A theme override containing optional color and font scheme replacements.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Override {
    pub colors: Option<Palette>,
    pub fonts: Option<FontSet>,
}

impl Override {
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    #[must_use]
    pub fn colors(mut self, value: Palette) -> Self {
        self.colors = Some(value);
        self
    }

    #[must_use]
    pub fn fonts(mut self, value: FontSet) -> Self {
        self.fonts = Some(value);
        self
    }
}

pub(crate) fn validate_name(kind: &str, value: &str) -> Result<()> {
    if value.is_empty() || value.chars().count() > MAX_NAME_CHARS {
        return Err(invalid(format!(
            "{kind} name is empty or exceeds {MAX_NAME_CHARS} characters"
        )));
    }
    validate_xml_text(kind, value)?;
    Ok(())
}

// An explicitly empty color-scheme label or supplemental typeface is a
// valid string in DrawingML. Keep the normal size and XML character limits.
pub(super) fn validate_label(kind: &str, value: &str) -> Result<()> {
    if value.is_empty() {
        Ok(())
    } else {
        validate_name(kind, value)
    }
}

pub(crate) fn validate_xml_text(kind: &str, value: &str) -> Result<()> {
    if let Some(character) = value.chars().find(|character| !is_xml_1_0(*character)) {
        return Err(invalid(format!(
            "{kind} contains an XML 1.0 forbidden character U+{:04X}",
            u32::from(character)
        )));
    }
    Ok(())
}

fn is_xml_1_0(character: char) -> bool {
    matches!(character, '\u{9}' | '\u{A}' | '\u{D}')
        || matches!(character, '\u{20}'..='\u{D7FF}')
        || matches!(character, '\u{E000}'..='\u{FFFD}')
        || matches!(character, '\u{10000}'..='\u{10FFFF}')
}

pub(crate) fn validate_palette(value: &Palette) -> Result<()> {
    validate_name("color palette", value.name())?;
    validate_slots(value)
}

pub(super) fn retained_palette(value: &Palette) -> Result<()> {
    validate_label("color palette", value.name())?;
    validate_slots(value)
}

fn validate_slots(value: &Palette) -> Result<()> {
    if value.values.len() != Slot::ALL.len()
        || Slot::ALL.iter().any(|slot| value.color(*slot).is_none())
    {
        return Err(invalid(
            "color palette must contain every DrawingML slot exactly once",
        ));
    }
    for (_, color) in value.values() {
        match color {
            Color::Rgb(value)
            | Color::System {
                last: Some(value), ..
            } => {
                let _ = value;
            },
            Color::System { last: None, .. } => {},
            Color::UnknownSystem {
                kind,
                last: Some(value),
            } => {
                let _ = (kind, value);
            },
            Color::UnknownSystem { last: None, .. } => {},
        }
    }
    Ok(())
}

pub(crate) fn validate_fonts(value: &FontSet) -> Result<()> {
    check_faces(value, |kind, script| {
        ScriptCode::new(script.code.as_str())
            .map_err(|_| invalid(format!("invalid {kind} script code")))?;
        validate_name("script typeface", &script.typeface)
    })
}

pub(super) fn retained_fonts(value: &FontSet) -> Result<()> {
    check_faces(value, |_, script| {
        validate_label("theme script", script.code.as_str())?;
        validate_label("script typeface", &script.typeface)
    })
}

fn check_faces(value: &FontSet, check: impl Fn(&str, &Script) -> Result<()>) -> Result<()> {
    validate_name("font set", value.name())?;
    for (kind, face) in [("major", value.major()), ("minor", value.minor())] {
        validate_name(kind, &face.latin)?;
        validate_xml_text(&format!("{kind} east Asian typeface"), &face.east_asian)?;
        validate_xml_text(
            &format!("{kind} complex script typeface"),
            &face.complex_script,
        )?;
        if face.east_asian.chars().count() > MAX_NAME_CHARS
            || face.complex_script.chars().count() > MAX_NAME_CHARS
        {
            return Err(invalid(format!(
                "{kind} typeface exceeds {MAX_NAME_CHARS} characters"
            )));
        }
        if face.scripts.len() > MAX_SCRIPT_COUNT {
            return Err(invalid(format!("{kind} font has too many script entries")));
        }
        for script in &face.scripts {
            check(kind, script)?;
        }
    }
    Ok(())
}

fn invalid(message: impl Into<String>) -> Error {
    Error::Invalid(message.into())
}
