//! Inert hyperlinks and event bindings attached to presentation shapes.

use super::media::{validate_bounded_xml_value, validate_href, validate_ncname};
use super::transition::KnownOrUnknown;
use super::{Sound, Speed};
use litchi_core::{Error, Result, xml::escape_xml};
use std::sync::Arc;

const PRESENTATION_ACTIONS: &[&str] = &[
    "none",
    "previous-page",
    "next-page",
    "first-page",
    "last-page",
    "hide",
    "stop",
    "execute",
    "show",
    "verb",
    "fade-out",
    "sound",
    "last-visited-page",
];

const PRESENTATION_EFFECTS: &[&str] = &[
    "none",
    "fade",
    "move",
    "stripes",
    "open",
    "close",
    "dissolve",
    "wavyline",
    "random",
    "lines",
    "laser",
    "appear",
    "hide",
    "move-short",
    "checkerboard",
    "rotate",
    "stretch",
];

const PRESENTATION_DIRECTIONS: &[&str] = &[
    "none",
    "from-left",
    "from-top",
    "from-right",
    "from-bottom",
    "from-center",
    "from-upper-left",
    "from-upper-right",
    "from-lower-left",
    "from-lower-right",
    "to-left",
    "to-top",
    "to-right",
    "to-bottom",
    "to-upper-left",
    "to-upper-right",
    "to-lower-right",
    "to-lower-left",
    "path",
    "spiral-inward-left",
    "spiral-inward-right",
    "spiral-outward-left",
    "spiral-outward-right",
    "vertical",
    "horizontal",
    "to-center",
    "clockwise",
    "counter-clockwise",
];

/// Action requested by an ODF presentation event listener.
///
/// Litchi preserves these requests as metadata and never invokes them.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Action {
    None,
    PreviousPage,
    NextPage,
    FirstPage,
    LastPage,
    Hide,
    Stop,
    Execute,
    Show,
    Verb,
    FadeOut,
    Sound,
    LastVisitedPage,
}

impl Action {
    pub(crate) fn parse(value: &str) -> Result<Self> {
        match value {
            "none" => Ok(Self::None),
            "previous-page" => Ok(Self::PreviousPage),
            "next-page" => Ok(Self::NextPage),
            "first-page" => Ok(Self::FirstPage),
            "last-page" => Ok(Self::LastPage),
            "hide" => Ok(Self::Hide),
            "stop" => Ok(Self::Stop),
            "execute" => Ok(Self::Execute),
            "show" => Ok(Self::Show),
            "verb" => Ok(Self::Verb),
            "fade-out" => Ok(Self::FadeOut),
            "sound" => Ok(Self::Sound),
            "last-visited-page" => Ok(Self::LastVisitedPage),
            _ => Err(invalid("presentation:action", value)),
        }
    }

    /// The ODF lexical action name used when authoring an event listener.
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::PreviousPage => "previous-page",
            Self::NextPage => "next-page",
            Self::FirstPage => "first-page",
            Self::LastPage => "last-page",
            Self::Hide => "hide",
            Self::Stop => "stop",
            Self::Execute => "execute",
            Self::Show => "show",
            Self::Verb => "verb",
            Self::FadeOut => "fade-out",
            Self::Sound => "sound",
            Self::LastVisitedPage => "last-visited-page",
        }
    }

    /// Return every schema-defined action value.
    #[must_use]
    pub fn supported_values() -> &'static [&'static str] {
        PRESENTATION_ACTIONS
    }
}

/// Index of a schema-defined presentation effect.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct KnownEffect(u16);

impl KnownEffect {
    #[must_use]
    pub const fn index(self) -> u16 {
        self.0
    }

    #[must_use]
    pub fn as_str(self) -> &'static str {
        PRESENTATION_EFFECTS[self.0 as usize]
    }
}

/// Visual effect used by a presentation event action.
///
/// Unknown producer values are retained as bounded opaque values.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum Effect {
    Known(KnownEffect),
    Unknown(Box<str>),
}

impl Effect {
    /// The no-op effect.
    #[must_use]
    pub const fn none() -> Self {
        Self::Known(KnownEffect(0))
    }

    /// The standard appear effect.
    #[must_use]
    pub const fn appear() -> Self {
        Self::Known(KnownEffect(11))
    }

    /// Create a schema-defined presentation effect.
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn new(value: impl Into<String>) -> Result<Self> {
        let effect = value.into();
        if effect.is_empty() || effect.len() > 4096 || effect.chars().any(char::is_control) {
            return Err(invalid("presentation:effect", &effect));
        }
        let value = PRESENTATION_EFFECTS
            .iter()
            .position(|candidate| *candidate == effect)
            .map(|index| Self::Known(KnownEffect(index as u16)))
            .unwrap_or_else(|| Self::Unknown(effect.into_boxed_str()));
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

    #[must_use]
    pub const fn is_known(&self) -> bool {
        matches!(self, Self::Known(_))
    }

    /// Return every schema-defined value.
    #[must_use]
    pub fn supported_values() -> &'static [&'static str] {
        PRESENTATION_EFFECTS
    }
}

/// Index of a schema-defined presentation effect direction.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct KnownEffectDirection(u16);

impl KnownEffectDirection {
    #[must_use]
    pub const fn index(self) -> u16 {
        self.0
    }

    #[must_use]
    pub fn as_str(self) -> &'static str {
        PRESENTATION_DIRECTIONS[self.0 as usize]
    }
}

/// Direction used by a presentation event effect.
///
/// Unknown producer values are retained as bounded opaque values.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum EffectDirection {
    Known(KnownEffectDirection),
    Unknown(Box<str>),
}

impl EffectDirection {
    /// No directional movement.
    #[must_use]
    pub const fn none() -> Self {
        Self::Known(KnownEffectDirection(0))
    }

    /// Start the effect from the left edge.
    #[must_use]
    pub const fn from_left() -> Self {
        Self::Known(KnownEffectDirection(1))
    }

    /// Create a schema-defined presentation effect direction.
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn new(value: impl Into<String>) -> Result<Self> {
        let direction = value.into();
        if direction.is_empty() || direction.len() > 4096 || direction.chars().any(char::is_control)
        {
            return Err(invalid("presentation:direction", &direction));
        }
        let value = PRESENTATION_DIRECTIONS
            .iter()
            .position(|candidate| *candidate == direction)
            .map(|index| Self::Known(KnownEffectDirection(index as u16)))
            .unwrap_or_else(|| Self::Unknown(direction.into_boxed_str()));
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

    #[must_use]
    pub const fn is_known(&self) -> bool {
        matches!(self, Self::Known(_))
    }

    /// Return every schema-defined value.
    #[must_use]
    pub fn supported_values() -> &'static [&'static str] {
        PRESENTATION_DIRECTIONS
    }
}

/// Inert presentation action metadata attached to a shape event.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct EventListener {
    pub event_name: String,
    pub action: Action,
    pub(crate) action_unknown: Option<Box<str>>,
    pub effect: Option<Effect>,
    pub direction: Option<EffectDirection>,
    pub speed: Option<Speed>,
    pub(crate) speed_unknown: Option<Box<str>>,
    pub start_scale: Option<String>,
    /// Optional action target. Its serialized `XLink` type is always `simple`.
    pub href: Option<String>,
    pub show_embed: bool,
    pub actuate_on_request: bool,
    pub verb: Option<u64>,
    pub sound: Option<Sound>,
}

impl EventListener {
    /// Create a presentation action binding.
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn new(event_name: impl Into<String>, action: Action) -> Result<Self> {
        let name = event_name.into();
        validate_bounded_xml_value(&name, "presentation event name")?;
        Ok(Self {
            event_name: name,
            action,
            action_unknown: None,
            effect: None,
            direction: None,
            speed: None,
            speed_unknown: None,
            start_scale: None,
            href: None,
            show_embed: false,
            actuate_on_request: false,
            verb: None,
            sound: None,
        })
    }

    /// Distinguish a known action from an unknown producer action.
    #[must_use]
    pub fn action_value(&self) -> KnownOrUnknown<Action> {
        self.action_unknown
            .clone()
            .map(KnownOrUnknown::Unknown)
            .unwrap_or(KnownOrUnknown::Known(self.action))
    }

    /// Distinguish an absent speed from an unknown producer speed.
    #[must_use]
    pub fn speed_value(&self) -> Option<KnownOrUnknown<Speed>> {
        self.speed
            .map(KnownOrUnknown::Known)
            .or_else(|| self.speed_unknown.clone().map(KnownOrUnknown::Unknown))
    }

    pub(crate) fn validate(&self) -> Result<()> {
        validate_bounded_xml_value(&self.event_name, "presentation event name")?;
        if let Some(start_scale) = &self.start_scale {
            validate_percent(start_scale)?;
        }
        if let Some(href) = &self.href {
            validate_href(href)?;
        } else if self.show_embed || self.actuate_on_request {
            return Err(Error::InvalidFormat(
                "presentation action XLink behavior requires an href".to_string(),
            ));
        }
        if let Some(sound) = &self.sound {
            validate_transition_sound(sound, "presentation action sound")?;
        }
        Ok(())
    }
}

/// Inert script binding attached to a shape event.
///
/// Exactly one of `macro_name` and `href` must be present. Litchi never executes
/// either form.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ScriptEventListener {
    pub event_name: String,
    pub language: String,
    pub macro_name: Option<String>,
    pub href: Option<String>,
    pub actuate_on_request: bool,
}

impl ScriptEventListener {
    /// Create an inert macro-name binding.
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn macro_binding(
        event_name: impl Into<String>,
        language: impl Into<String>,
        macro_name: impl Into<String>,
    ) -> Result<Self> {
        let listener = Self {
            event_name: event_name.into(),
            language: language.into(),
            macro_name: Some(macro_name.into()),
            href: None,
            actuate_on_request: false,
        };
        listener.validate()?;
        Ok(listener)
    }

    /// Create an inert external script reference.
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn external_binding(
        event_name: impl Into<String>,
        language: impl Into<String>,
        href: impl Into<String>,
    ) -> Result<Self> {
        let listener = Self {
            event_name: event_name.into(),
            language: language.into(),
            macro_name: None,
            href: Some(href.into()),
            actuate_on_request: false,
        };
        listener.validate()?;
        Ok(listener)
    }

    pub(crate) fn validate(&self) -> Result<()> {
        validate_bounded_xml_value(&self.event_name, "script event name")?;
        validate_bounded_xml_value(&self.language, "script language")?;
        if self.macro_name.is_some() == self.href.is_some() {
            return Err(Error::InvalidFormat(
                "script event listener requires exactly one macro name or href".to_string(),
            ));
        }
        if let Some(macro_name) = &self.macro_name {
            validate_bounded_xml_value(macro_name, "script macro name")?;
        }
        if let Some(href) = &self.href {
            validate_href(href)?;
        } else if self.actuate_on_request {
            return Err(Error::InvalidFormat(
                "script listener xlink:actuate requires an href".to_string(),
            ));
        }
        Ok(())
    }
}

/// An inert event listener attached to a drawing shape.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ShapeEventListener {
    Action(Box<EventListener>),
    Script(ScriptEventListener),
}

/// `xlink:show` behavior for a drawing hyperlink.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum HyperlinkShow {
    New,
    Replace,
}

impl HyperlinkShow {
    pub(crate) fn parse(value: &str) -> Result<Self> {
        match value {
            "new" => Ok(Self::New),
            "replace" => Ok(Self::Replace),
            _ => Err(invalid("draw:a xlink:show", value)),
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::New => "new",
            Self::Replace => "replace",
        }
    }
}

/// Hyperlink metadata attached to a drawing. The same wrapper can
/// supply the target for multiple drawings on a page.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DrawingHyperlink {
    href: Arc<str>,
    actuate_on_request: bool,
    show: Option<HyperlinkShow>,
    target_frame_name: Option<Arc<str>>,
    name: Option<Arc<str>>,
    title: Option<Arc<str>>,
    server_map: Option<bool>,
    xml_id: Option<Arc<str>>,
}

impl DrawingHyperlink {
    /// Create a hyperlink. The serialized `XLink` type is always `simple`.
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn new(href: impl Into<String>) -> Result<Self> {
        let target = href.into();
        validate_href(&target)?;
        Ok(Self {
            href: target.into(),
            actuate_on_request: false,
            show: None,
            target_frame_name: None,
            name: None,
            title: None,
            server_map: None,
            xml_id: None,
        })
    }

    #[must_use]
    pub fn href(&self) -> &str {
        &self.href
    }

    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn set_href(&mut self, href: impl Into<String>) -> Result<()> {
        let target = href.into();
        validate_href(&target)?;
        self.href = target.into();
        Ok(())
    }

    #[must_use]
    pub fn actuate_on_request(&self) -> bool {
        self.actuate_on_request
    }

    pub fn set_actuate_on_request(&mut self, value: bool) {
        self.actuate_on_request = value;
    }

    #[must_use]
    pub fn show(&self) -> Option<HyperlinkShow> {
        self.show
    }

    pub fn set_show(&mut self, value: Option<HyperlinkShow>) {
        self.show = value;
    }

    #[must_use]
    pub fn target_frame_name(&self) -> Option<&str> {
        self.target_frame_name.as_deref()
    }

    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn set_target_frame_name(&mut self, value: Option<String>) -> Result<()> {
        validate_optional(value.as_deref(), "hyperlink target frame name")?;
        self.target_frame_name = value.map(Into::into);
        Ok(())
    }

    #[must_use]
    pub fn name(&self) -> Option<&str> {
        self.name.as_deref()
    }

    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn set_name(&mut self, value: Option<String>) -> Result<()> {
        validate_optional(value.as_deref(), "hyperlink name")?;
        self.name = value.map(Into::into);
        Ok(())
    }

    #[must_use]
    pub fn title(&self) -> Option<&str> {
        self.title.as_deref()
    }

    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn set_title(&mut self, value: Option<String>) -> Result<()> {
        validate_optional(value.as_deref(), "hyperlink title")?;
        self.title = value.map(Into::into);
        Ok(())
    }

    #[must_use]
    pub fn server_map(&self) -> Option<bool> {
        self.server_map
    }

    pub fn set_server_map(&mut self, value: Option<bool>) {
        self.server_map = value;
    }

    #[must_use]
    pub fn xml_id(&self) -> Option<&str> {
        self.xml_id.as_deref()
    }

    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn set_xml_id(&mut self, value: Option<String>) -> Result<()> {
        if let Some(xml_id) = &value {
            validate_ncname(xml_id, "hyperlink XML ID")?;
        }
        self.xml_id = value.map(Into::into);
        Ok(())
    }

    // Share potentially large attributes. A projection that writes the
    // shapes separately may emit the wrapper's XML ID only once.
    pub(crate) fn for_shape(&self, repeated: bool) -> Self {
        let mut link = self.clone();
        if repeated {
            link.xml_id = None;
        }
        link
    }

    pub(crate) fn validate(&self) -> Result<()> {
        validate_href(&self.href)?;
        validate_optional(
            self.target_frame_name.as_deref(),
            "hyperlink target frame name",
        )?;
        validate_optional(self.name.as_deref(), "hyperlink name")?;
        validate_optional(self.title.as_deref(), "hyperlink title")?;
        if let Some(xml_id) = &self.xml_id {
            validate_ncname(xml_id, "hyperlink XML ID")?;
        }
        Ok(())
    }

    pub(crate) fn write_open_xml(&self, output: &mut String) -> Result<()> {
        self.validate()?;
        output.push_str("<draw:a xlink:type=\"simple\" xlink:href=\"");
        output.push_str(&escape_xml(&self.href));
        output.push('"');
        if self.actuate_on_request {
            output.push_str(" xlink:actuate=\"onRequest\"");
        }
        if let Some(show) = self.show {
            push_attribute(output, "xlink:show", show.as_str());
        }
        if let Some(value) = &self.target_frame_name {
            push_attribute(output, "office:target-frame-name", value);
        }
        if let Some(value) = &self.name {
            push_attribute(output, "office:name", value);
        }
        if let Some(value) = &self.title {
            push_attribute(output, "office:title", value);
        }
        if let Some(value) = self.server_map {
            push_attribute(
                output,
                "office:server-map",
                if value { "true" } else { "false" },
            );
        }
        if let Some(value) = &self.xml_id {
            push_attribute(output, "xml:id", value);
        }
        output.push('>');
        Ok(())
    }
}

fn invalid(name: &str, value: &str) -> Error {
    Error::InvalidFormat(format!("invalid {name} value '{value}'"))
}

pub(crate) fn validate_event_listeners(listeners: &[ShapeEventListener]) -> Result<()> {
    if listeners.len() > 4096 {
        return Err(Error::InvalidFormat(
            "ODP shape exceeds 4096 event listeners".to_string(),
        ));
    }
    for listener in listeners {
        match listener {
            ShapeEventListener::Action(action) => action.validate()?,
            ShapeEventListener::Script(script) => script.validate()?,
        }
    }
    Ok(())
}

pub(crate) fn write_event_listeners(
    output: &mut String,
    listeners: &[ShapeEventListener],
) -> Result<()> {
    validate_event_listeners(listeners)?;
    if listeners.is_empty() {
        return Ok(());
    }
    output.push_str("<office:event-listeners>");
    for listener in listeners {
        match listener {
            ShapeEventListener::Script(script) => {
                output.push_str("<script:event-listener");
                push_attribute(output, "script:event-name", &script.event_name);
                push_attribute(output, "script:language", &script.language);
                if let Some(value) = &script.macro_name {
                    push_attribute(output, "script:macro-name", value);
                }
                if let Some(value) = &script.href {
                    push_attribute(output, "xlink:type", "simple");
                    push_attribute(output, "xlink:href", value);
                    if script.actuate_on_request {
                        push_attribute(output, "xlink:actuate", "onRequest");
                    }
                }
                output.push_str("/>");
            },
            ShapeEventListener::Action(action) => {
                output.push_str("<presentation:event-listener");
                push_attribute(output, "script:event-name", &action.event_name);
                push_attribute(
                    output,
                    "presentation:action",
                    action
                        .action_unknown
                        .as_deref()
                        .unwrap_or_else(|| action.action.as_str()),
                );
                if let Some(value) = &action.effect {
                    push_attribute(output, "presentation:effect", value.as_str());
                }
                if let Some(value) = &action.direction {
                    push_attribute(output, "presentation:direction", value.as_str());
                }
                if let Some(value) = action
                    .speed_unknown
                    .as_deref()
                    .or_else(|| action.speed.map(Speed::as_str))
                {
                    push_attribute(output, "presentation:speed", value);
                }
                if let Some(value) = &action.start_scale {
                    push_attribute(output, "presentation:start-scale", value);
                }
                if let Some(value) = &action.href {
                    push_attribute(output, "xlink:type", "simple");
                    push_attribute(output, "xlink:href", value);
                    if action.show_embed {
                        push_attribute(output, "xlink:show", "embed");
                    }
                    if action.actuate_on_request {
                        push_attribute(output, "xlink:actuate", "onRequest");
                    }
                }
                if let Some(value) = action.verb {
                    push_attribute(output, "presentation:verb", &value.to_string());
                }
                if let Some(sound) = &action.sound {
                    output.push('>');
                    write_sound(output, sound)?;
                    output.push_str("</presentation:event-listener>");
                } else {
                    output.push_str("/>");
                }
            },
        }
    }
    output.push_str("</office:event-listeners>");
    Ok(())
}

fn write_sound(output: &mut String, sound: &Sound) -> Result<()> {
    validate_transition_sound(sound, "presentation action sound")?;
    output.push_str("<presentation:sound xlink:type=\"simple\"");
    push_attribute(output, "xlink:href", &sound.href);
    if sound.actuate_on_request {
        push_attribute(output, "xlink:actuate", "onRequest");
    }
    if let Some(show) = sound.show {
        push_attribute(output, "xlink:show", show.as_str());
    }
    if let Some(play_full) = sound.play_full {
        push_attribute(
            output,
            "presentation:play-full",
            if play_full { "true" } else { "false" },
        );
    }
    if let Some(xml_id) = &sound.xml_id {
        push_attribute(output, "xml:id", xml_id);
    }
    output.push_str("/>");
    Ok(())
}

fn validate_transition_sound(sound: &Sound, description: &str) -> Result<()> {
    validate_href(&sound.href)?;
    if let Some(xml_id) = &sound.xml_id {
        validate_ncname(xml_id, &format!("{description} XML ID"))?;
    }
    Ok(())
}

fn validate_optional(value: Option<&str>, description: &str) -> Result<()> {
    if let Some(text) = value {
        validate_bounded_xml_value(text, description)?;
    }
    Ok(())
}

fn validate_percent(value: &str) -> Result<()> {
    validate_bounded_xml_value(value, "presentation start scale")?;
    let mut number = value
        .strip_suffix('%')
        .filter(|number| !number.is_empty())
        .ok_or_else(|| invalid("presentation:start-scale", value))?;
    if let Some(unsigned) = number.strip_prefix('-') {
        number = unsigned;
    }
    let mut parts = number.split('.');
    let integer = parts.next().expect("split always yields one part");
    let fraction = parts.next();
    if parts.next().is_some()
        || (integer.is_empty() && fraction.is_none_or(str::is_empty))
        || !integer.bytes().all(|byte| byte.is_ascii_digit())
        || fraction.is_some_and(|part| !part.bytes().all(|byte| byte.is_ascii_digit()))
    {
        return Err(invalid("presentation:start-scale", value));
    }
    Ok(())
}

fn push_attribute(output: &mut String, name: &str, value: &str) {
    output.push(' ');
    output.push_str(name);
    output.push_str("=\"");
    output.push_str(&escape_xml(value));
    output.push('"');
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn exposes_all_schema_effect_values() {
        assert_eq!(Effect::none().as_str(), "none");
        assert_eq!(Effect::appear().as_str(), "appear");
        assert_eq!(EffectDirection::none().as_str(), "none");
        assert_eq!(EffectDirection::from_left().as_str(), "from-left");
        for value in Action::supported_values() {
            assert_eq!(Action::parse(value).unwrap().as_str(), *value);
        }
        for value in Effect::supported_values() {
            assert_eq!(Effect::new(*value).unwrap().as_str(), *value);
        }
        for value in EffectDirection::supported_values() {
            assert_eq!(EffectDirection::new(*value).unwrap().as_str(), *value);
        }
        let future_effect = Effect::new("future-effect").unwrap();
        assert!(!future_effect.is_known());
        assert_eq!(future_effect.as_str(), "future-effect");
        let future_direction = EffectDirection::new("future-direction").unwrap();
        assert!(!future_direction.is_known());
        assert_eq!(future_direction.as_str(), "future-direction");
    }

    #[test]
    fn rejects_ambiguous_script_bindings_and_invalid_percentages() {
        let mut listener =
            ScriptEventListener::macro_binding("dom:click", "ooo:script", "Standard.Module1.Main")
                .unwrap();
        listener.href = Some("Scripts/main.js".to_string());
        assert!(listener.validate().is_err());

        let mut action = EventListener::new("dom:click", Action::FadeOut).unwrap();
        action.start_scale = Some("fifty".to_string());
        assert!(action.validate().is_err());
    }

    #[test]
    fn serializes_event_metadata_without_executing_it() {
        let mut action = EventListener::new("dom:click", Action::Execute).unwrap();
        action.href = Some("https://example.invalid/app".to_string());
        action.show_embed = true;
        let listeners = vec![ShapeEventListener::Action(Box::new(action))];
        let mut xml = String::new();
        write_event_listeners(&mut xml, &listeners).unwrap();
        assert!(xml.contains("presentation:action=\"execute\""));
        assert!(xml.contains("xlink:href=\"https://example.invalid/app\""));
    }
}
