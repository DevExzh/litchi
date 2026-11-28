//! ODF presentation slide transition properties.

use litchi_core::RGBColor;
use litchi_core::{Error, Result};
use litchi_odf_common::datatype::{Duration, DurationValue};
use litchi_odf_common::value::parse_color;

const TRANSITION_STYLES: &[&str] = &[
    "none",
    "fade-from-left",
    "fade-from-top",
    "fade-from-right",
    "fade-from-bottom",
    "fade-from-upperleft",
    "fade-from-upperright",
    "fade-from-lowerleft",
    "fade-from-lowerright",
    "move-from-left",
    "move-from-top",
    "move-from-right",
    "move-from-bottom",
    "move-from-upperleft",
    "move-from-upperright",
    "move-from-lowerleft",
    "move-from-lowerright",
    "uncover-to-left",
    "uncover-to-top",
    "uncover-to-right",
    "uncover-to-bottom",
    "uncover-to-upperleft",
    "uncover-to-upperright",
    "uncover-to-lowerleft",
    "uncover-to-lowerright",
    "fade-to-center",
    "fade-from-center",
    "vertical-stripes",
    "horizontal-stripes",
    "clockwise",
    "counterclockwise",
    "open-vertical",
    "open-horizontal",
    "close-vertical",
    "close-horizontal",
    "wavyline-from-left",
    "wavyline-from-top",
    "wavyline-from-right",
    "wavyline-from-bottom",
    "spiralin-left",
    "spiralin-right",
    "spiralout-left",
    "spiralout-right",
    "roll-from-top",
    "roll-from-left",
    "roll-from-right",
    "roll-from-bottom",
    "stretch-from-left",
    "stretch-from-top",
    "stretch-from-right",
    "stretch-from-bottom",
    "vertical-lines",
    "horizontal-lines",
    "dissolve",
    "random",
    "vertical-checkerboard",
    "horizontal-checkerboard",
    "interlocking-horizontal-left",
    "interlocking-horizontal-right",
    "interlocking-vertical-top",
    "interlocking-vertical-bottom",
    "fly-away",
    "open",
    "close",
    "melt",
];

/// A typed value or a bounded producer-specific wire spelling.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum KnownOrUnknown<T> {
    Known(T),
    Unknown(Box<str>),
}

/// Legacy ODF transition trigger behavior.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Type {
    /// Advance only when requested by the presenter.
    Manual,
    /// Advance after the slide duration.
    Automatic,
    /// Allow both automatic and manual advancement.
    SemiAutomatic,
}

impl Type {
    pub(crate) fn parse(value: &str) -> Result<Self> {
        match value {
            "manual" => Ok(Self::Manual),
            "automatic" => Ok(Self::Automatic),
            "semi-automatic" => Ok(Self::SemiAutomatic),
            _ => Err(invalid("presentation:transition-type", value)),
        }
    }

    /// The ODF lexical transition trigger name.
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Manual => "manual",
            Self::Automatic => "automatic",
            Self::SemiAutomatic => "semi-automatic",
        }
    }
}

/// ODF transition speed.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Speed {
    /// Slow transition.
    Slow,
    /// Medium transition.
    Medium,
    /// Fast transition.
    Fast,
}

impl Speed {
    pub(crate) fn parse(value: &str) -> Result<Self> {
        match value {
            "slow" => Ok(Self::Slow),
            "medium" => Ok(Self::Medium),
            "fast" => Ok(Self::Fast),
            _ => Err(invalid("presentation:transition-speed", value)),
        }
    }

    /// The ODF lexical transition speed name.
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Slow => "slow",
            Self::Medium => "medium",
            Self::Fast => "fast",
        }
    }
}

/// SMIL transition direction.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Direction {
    /// Play the transition in its normal direction.
    Forward,
    /// Play the transition in reverse.
    Reverse,
}

impl Direction {
    pub(crate) fn parse(value: &str) -> Result<Self> {
        match value {
            "forward" => Ok(Self::Forward),
            "reverse" => Ok(Self::Reverse),
            _ => Err(invalid("smil:direction", value)),
        }
    }

    /// The ODF lexical transition direction name.
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Forward => "forward",
            Self::Reverse => "reverse",
        }
    }
}

/// Index of a schema-defined legacy transition style.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct KnownStyle(u16);

impl KnownStyle {
    /// The zero-based position in [`Style::supported_values`].
    #[must_use]
    pub const fn index(self) -> u16 {
        self.0
    }

    /// The schema lexical value.
    #[must_use]
    pub fn as_str(self) -> &'static str {
        TRANSITION_STYLES[self.0 as usize]
    }
}

/// A `presentation:transition-style` value.
///
/// Known schema values are represented by a bounded typed index. A producer
/// extension is retained as an opaque lexical value so opening and rewriting a
/// document does not discard data introduced by a newer ODF version.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum Style {
    /// A value from the ODF transition-style vocabulary.
    Known(KnownStyle),
    /// A bounded producer extension or future vocabulary value.
    Unknown(Box<str>),
}

impl Style {
    /// The no-op transition.
    #[must_use]
    pub const fn none() -> Self {
        Self::Known(KnownStyle(0))
    }

    /// A common fade transition entering from the left.
    #[must_use]
    pub const fn fade_from_left() -> Self {
        Self::Known(KnownStyle(1))
    }

    /// Parse a transition style defined by ODF 1.0 through 1.2.
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn new(value: impl Into<String>) -> Result<Self> {
        let style = value.into();
        if style.is_empty() || style.len() > 4096 || style.chars().any(char::is_control) {
            return Err(invalid("presentation:transition-style", &style));
        }
        let value = TRANSITION_STYLES
            .iter()
            .position(|candidate| *candidate == style)
            .map(|index| Self::Known(KnownStyle(index as u16)))
            .unwrap_or_else(|| Self::Unknown(style.into_boxed_str()));
        Ok(value)
    }

    /// Return the ODF lexical value.
    #[must_use]
    pub fn as_str(&self) -> &str {
        match self {
            Self::Known(value) => value.as_str(),
            Self::Unknown(value) => value,
        }
    }

    /// Whether this value belongs to the published ODF vocabulary.
    #[must_use]
    pub const fn is_known(&self) -> bool {
        matches!(self, Self::Known(_))
    }

    /// Return every transition style allowed by the ODF schema.
    #[must_use]
    pub fn supported_values() -> &'static [&'static str] {
        TRANSITION_STYLES
    }
}

/// How a transition sound link should be presented.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SoundShow {
    /// Open the linked resource in a new context.
    New,
    /// Replace the current context.
    Replace,
}

impl SoundShow {
    pub(crate) fn parse(value: &str) -> Result<Self> {
        match value {
            "new" => Ok(Self::New),
            "replace" => Ok(Self::Replace),
            _ => Err(invalid("xlink:show", value)),
        }
    }

    pub(crate) const fn as_str(self) -> &'static str {
        match self {
            Self::New => "new",
            Self::Replace => "replace",
        }
    }
}

/// Sound played with a slide transition.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Sound {
    /// Package-relative or external sound URI.
    pub href: String,
    /// Whether to play the complete sound.
    pub play_full: Option<bool>,
    /// Whether `xlink:actuate="onRequest"` is explicitly present.
    pub actuate_on_request: bool,
    /// Optional `XLink` presentation behavior.
    pub show: Option<SoundShow>,
    /// Optional XML identifier.
    pub xml_id: Option<String>,
}

/// A validated SMIL fade color with its exact XML spelling retained.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FadeColor {
    color: RGBColor,
    lexical: Box<str>,
}

impl FadeColor {
    pub fn new(value: impl Into<String>) -> Result<Self> {
        let lexical = value.into();
        let color = parse_color(&lexical).map_err(|_| invalid("smil:fadeColor", &lexical))?;
        Ok(Self {
            color,
            lexical: lexical.into(),
        })
    }

    #[must_use]
    pub fn color(&self) -> RGBColor {
        self.color
    }
    #[must_use]
    pub fn as_str(&self) -> &str {
        &self.lexical
    }
}

impl Sound {
    /// Create a transition sound link.
    pub fn new(href: impl Into<String>) -> Self {
        Self {
            href: href.into(),
            play_full: None,
            actuate_on_request: false,
            show: None,
            xml_id: None,
        }
    }
}

/// Complete drawing-page transition configuration for a slide.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Transition {
    pub(crate) transition_type: Option<Type>,
    pub(crate) transition_type_unknown: Option<Box<str>>,
    pub(crate) style: Option<Style>,
    pub(crate) speed: Option<Speed>,
    pub(crate) speed_unknown: Option<Box<str>>,
    pub(crate) smil_type: Option<String>,
    pub(crate) smil_subtype: Option<String>,
    pub(crate) direction: Option<Direction>,
    pub(crate) direction_unknown: Option<Box<str>>,
    pub(crate) fade_color: Option<FadeColor>,
    pub(crate) fade_color_unknown: Option<Box<str>>,
    pub(crate) duration: Option<DurationValue>,
    pub(crate) duration_unknown: Option<Box<str>>,
    pub(crate) sound: Option<Sound>,
}

impl Transition {
    /// Create an empty transition configuration.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Legacy transition trigger behavior.
    #[must_use]
    pub fn transition_type(&self) -> Option<Type> {
        self.transition_type
    }

    /// Distinguish an absent transition type from a producer-specific value.
    #[must_use]
    pub fn transition_type_value(&self) -> Option<KnownOrUnknown<Type>> {
        self.transition_type.map(KnownOrUnknown::Known).or_else(|| {
            self.transition_type_unknown
                .clone()
                .map(KnownOrUnknown::Unknown)
        })
    }

    pub(crate) fn transition_type_lexical(&self) -> Option<&str> {
        self.transition_type_unknown
            .as_deref()
            .or_else(|| self.transition_type.map(Type::as_str))
    }

    /// Set the legacy transition trigger behavior.
    pub fn set_transition_type(&mut self, value: Option<Type>) -> &mut Self {
        self.transition_type = value;
        self.transition_type_unknown = None;
        self
    }

    /// Legacy ODF transition style.
    #[must_use]
    pub fn style(&self) -> Option<&Style> {
        self.style.as_ref()
    }

    /// Set the legacy ODF transition style.
    pub fn set_style(&mut self, value: Option<Style>) -> &mut Self {
        self.style = value;
        self
    }

    /// Transition speed.
    #[must_use]
    pub fn speed(&self) -> Option<Speed> {
        self.speed
    }

    /// Distinguish an absent transition speed from a producer-specific value.
    #[must_use]
    pub fn speed_value(&self) -> Option<KnownOrUnknown<Speed>> {
        self.speed
            .map(KnownOrUnknown::Known)
            .or_else(|| self.speed_unknown.clone().map(KnownOrUnknown::Unknown))
    }

    pub(crate) fn speed_lexical(&self) -> Option<&str> {
        self.speed_unknown
            .as_deref()
            .or_else(|| self.speed.map(Speed::as_str))
    }

    /// Set the transition speed.
    pub fn set_speed(&mut self, value: Option<Speed>) -> &mut Self {
        self.speed = value;
        self.speed_unknown = None;
        self
    }

    /// SMIL transition type.
    #[must_use]
    pub fn smil_type(&self) -> Option<&str> {
        self.smil_type.as_deref()
    }

    /// Set the SMIL transition type.
    pub fn set_smil_type(&mut self, value: Option<impl Into<String>>) -> &mut Self {
        self.smil_type = value.map(Into::into);
        self
    }

    /// SMIL transition subtype.
    #[must_use]
    pub fn smil_subtype(&self) -> Option<&str> {
        self.smil_subtype.as_deref()
    }

    /// Set the SMIL transition subtype.
    pub fn set_smil_subtype(&mut self, value: Option<impl Into<String>>) -> &mut Self {
        self.smil_subtype = value.map(Into::into);
        self
    }

    /// SMIL transition direction.
    #[must_use]
    pub fn direction(&self) -> Option<Direction> {
        self.direction
    }

    /// Distinguish an absent direction from a producer-specific value.
    #[must_use]
    pub fn direction_value(&self) -> Option<KnownOrUnknown<Direction>> {
        self.direction
            .map(KnownOrUnknown::Known)
            .or_else(|| self.direction_unknown.clone().map(KnownOrUnknown::Unknown))
    }

    pub(crate) fn direction_lexical(&self) -> Option<&str> {
        self.direction_unknown
            .as_deref()
            .or_else(|| self.direction.map(Direction::as_str))
    }

    /// Set the SMIL transition direction.
    pub fn set_direction(&mut self, value: Option<Direction>) -> &mut Self {
        self.direction = value;
        self.direction_unknown = None;
        self
    }

    /// SMIL fade color as `#RRGGBB`.
    #[must_use]
    pub fn fade_color(&self) -> Option<&FadeColor> {
        self.fade_color.as_ref()
    }

    /// Distinguish an absent fade color from a producer-specific spelling.
    #[must_use]
    pub fn fade_color_value(&self) -> Option<KnownOrUnknown<FadeColor>> {
        self.fade_color
            .clone()
            .map(KnownOrUnknown::Known)
            .or_else(|| self.fade_color_unknown.clone().map(KnownOrUnknown::Unknown))
    }

    /// Set the SMIL fade color, validating the ODF color grammar.
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn set_fade_color(&mut self, value: Option<FadeColor>) -> Result<&mut Self> {
        self.fade_color = value;
        self.fade_color_unknown = None;
        Ok(self)
    }

    /// Parse a wire fade-color spelling at the XML boundary.
    pub fn set_fade_color_wire(&mut self, value: Option<impl Into<String>>) -> Result<&mut Self> {
        let Some(value) = value.map(Into::into) else {
            self.fade_color = None;
            self.fade_color_unknown = None;
            return Ok(self);
        };
        match FadeColor::new(value.clone()) {
            Ok(parsed) => self.set_fade_color(Some(parsed)),
            Err(_) => {
                self.fade_color = None;
                self.fade_color_unknown = Some(preserve_wire(&value)?);
                Ok(self)
            },
        }
    }

    /// Automatic slide duration as an XML Schema duration.
    #[must_use]
    pub fn duration(&self) -> Option<&DurationValue> {
        self.duration.as_ref()
    }

    /// Distinguish an absent duration from a producer-specific spelling.
    #[must_use]
    pub fn duration_value(&self) -> Option<KnownOrUnknown<DurationValue>> {
        self.duration
            .clone()
            .map(KnownOrUnknown::Known)
            .or_else(|| self.duration_unknown.clone().map(KnownOrUnknown::Unknown))
    }

    /// Set the automatic slide duration, validating its complete lexical form.
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn set_duration(&mut self, value: Option<DurationValue>) -> Result<&mut Self> {
        self.duration = value;
        self.duration_unknown = None;
        Ok(self)
    }

    /// Parse a wire XML Schema duration at the XML boundary.
    pub fn set_duration_wire(&mut self, value: Option<impl Into<String>>) -> Result<&mut Self> {
        let Some(text) = value.map(Into::into) else {
            self.duration = None;
            self.duration_unknown = None;
            return Ok(self);
        };
        match Duration::decode_exact(&text) {
            Ok(parsed) => self.set_duration(Some(parsed)),
            Err(_) => {
                self.duration = None;
                self.duration_unknown = Some(preserve_wire(&text)?);
                Ok(self)
            },
        }
    }

    /// Transition sound.
    #[must_use]
    pub fn sound(&self) -> Option<&Sound> {
        self.sound.as_ref()
    }

    /// Set or clear the transition sound.
    pub fn set_sound(&mut self, value: Option<Sound>) -> &mut Self {
        self.sound = value;
        self
    }

    pub(crate) fn is_empty(&self) -> bool {
        self == &Self::default()
    }

    pub(crate) fn inherit_from(&mut self, parent: &Self) {
        if self.transition_type.is_none() && self.transition_type_unknown.is_none() {
            self.transition_type = parent.transition_type;
            self.transition_type_unknown
                .clone_from(&parent.transition_type_unknown);
        }
        if self.style.is_none() {
            self.style.clone_from(&parent.style);
        }
        if self.speed.is_none() && self.speed_unknown.is_none() {
            self.speed = parent.speed;
            self.speed_unknown.clone_from(&parent.speed_unknown);
        }
        if self.smil_type.is_none() {
            self.smil_type.clone_from(&parent.smil_type);
        }
        if self.smil_subtype.is_none() {
            self.smil_subtype.clone_from(&parent.smil_subtype);
        }
        if self.direction.is_none() && self.direction_unknown.is_none() {
            self.direction = parent.direction;
            self.direction_unknown.clone_from(&parent.direction_unknown);
        }
        if self.fade_color.is_none() && self.fade_color_unknown.is_none() {
            self.fade_color.clone_from(&parent.fade_color);
            self.fade_color_unknown
                .clone_from(&parent.fade_color_unknown);
        }
        if self.duration.is_none() && self.duration_unknown.is_none() {
            self.duration.clone_from(&parent.duration);
            self.duration_unknown.clone_from(&parent.duration_unknown);
        }
        if self.sound.is_none() {
            self.sound.clone_from(&parent.sound);
        }
    }
}

fn invalid(attribute: &str, value: &str) -> Error {
    Error::InvalidFormat(format!("invalid {attribute} value '{value}'"))
}

pub(crate) fn preserve_wire(value: &str) -> Result<Box<str>> {
    if value.is_empty() || value.len() > 4096 || value.chars().any(char::is_control) {
        return Err(Error::InvalidFormat(
            "ODP wire value exceeds its lexical limit".into(),
        ));
    }
    Ok(value.into())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn accepts_every_schema_transition_style() {
        assert_eq!(Style::none().as_str(), "none");
        assert_eq!(Style::fade_from_left().as_str(), "fade-from-left");
        for value in Style::supported_values() {
            assert_eq!(Style::new(*value).unwrap().as_str(), *value);
        }
        assert!(!Style::new("not-a-transition").unwrap().is_known());
        assert_eq!(
            Style::new("future-transition").unwrap().as_str(),
            "future-transition"
        );
    }

    #[test]
    fn validates_color_and_duration_without_partial_parses() {
        let mut transition = Transition::new();
        transition
            .set_fade_color(Some(FadeColor::new("#aB09fF").unwrap()))
            .unwrap();
        transition
            .set_duration(Some(Duration::decode_exact("P1Y2M3DT4H5M6.25S").unwrap()))
            .unwrap();
        assert!(FadeColor::new("red").is_err());
        assert!(Duration::decode_exact("PT1.S").is_err());
        assert_eq!(
            transition.fade_color().map(FadeColor::as_str),
            Some("#aB09fF")
        );
        assert_eq!(
            transition.duration().map(DurationValue::as_str),
            Some("P1Y2M3DT4H5M6.25S")
        );
    }

    #[test]
    fn child_values_override_inherited_transition_values() {
        let mut parent = Transition::new();
        parent
            .set_transition_type(Some(Type::Automatic))
            .set_speed(Some(Speed::Slow));
        parent
            .set_duration(Some(Duration::decode_exact("PT5S").unwrap()))
            .unwrap();

        let mut child = Transition::new();
        child.set_speed(Some(Speed::Fast));
        child.inherit_from(&parent);
        assert_eq!(child.transition_type(), Some(Type::Automatic));
        assert_eq!(child.speed(), Some(Speed::Fast));
        assert_eq!(child.duration().map(DurationValue::as_str), Some("PT5S"));
    }
}
