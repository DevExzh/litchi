//! Semantic `PresentationML` action-setting values.

use litchi_opc::PackURI;

/// The user interaction that activates an action setting.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Trigger {
    /// The action is configured for a click.
    Click,
    /// The action is configured for a pointer hover.
    Hover,
}

/// A reserved `PowerPoint` slide-show jump target.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Jump {
    /// End the slide show.
    EndShow,
    /// Jump to the first slide.
    FirstSlide,
    /// Jump to the last slide.
    LastSlide,
    /// Jump to the most recently viewed slide.
    LastSlideViewed,
    /// Jump to the next slide.
    NextSlide,
    /// Jump to the previous slide.
    PreviousSlide,
}

/// The recognized meaning of a stored action string.
///
/// The original action string remains available from [`Setting::action`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Kind {
    /// A regular hyperlink relationship without a `PowerPoint` action string.
    Hyperlink,
    /// A relationship-targeted jump to a slide in this presentation.
    SlideJump,
    /// A reserved presentation-relative slide-show jump.
    SlideShowJump(Jump),
    /// A named custom show identified by its stored numeric ID.
    CustomShow { id: u32 },
    /// An external file action.
    File,
    /// An external presentation action with its stored starting slide index.
    Presentation { start_slide_index: u32 },
    /// A macro action. The stored macro name remains inert in [`Setting::action`].
    Macro,
    /// An external-program action.
    Program,
    /// A media-playback action.
    Media,
    /// A setting without an action string or relationship reference.
    None,
    /// An action string outside the bounded recognized `PowerPoint` vocabulary.
    Unknown,
}

/// A declared relationship target attached to an action setting.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Target {
    /// An internal OPC target part.
    Internal {
        /// Absolute package part name.
        part_name: PackURI,
        /// Declared relationship type URI.
        relationship_type: String,
    },
    /// An external target retained as an inert string.
    External {
        /// Declared target URI or path.
        target: String,
        /// Declared relationship type URI.
        relationship_type: String,
    },
}

impl Target {
    /// Return the declared relationship type URI.
    #[inline]
    #[must_use]
    pub fn relationship_type(&self) -> &str {
        match self {
            Self::Internal {
                relationship_type, ..
            }
            | Self::External {
                relationship_type, ..
            } => relationship_type,
        }
    }

    /// Return the target part name for an internal relationship.
    #[inline]
    #[must_use]
    pub fn part_name(&self) -> Option<&PackURI> {
        match self {
            Self::Internal { part_name, .. } => Some(part_name),
            Self::External { .. } => None,
        }
    }

    /// Return the stored target string for an external relationship.
    #[inline]
    #[must_use]
    pub fn external_target(&self) -> Option<&str> {
        match self {
            Self::Internal { .. } => None,
            Self::External { target, .. } => Some(target),
        }
    }
}

/// An on/off setting of a click or hover action (`CT_Hyperlink`,
/// ECMA-376 Part 1, 20.1.2.2.23), written by
/// `Edit::set_shape_action_flag`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Flag {
    /// Highlight the shape when the action runs (`highlightClick`, off by
    /// default).
    HighlightClick,
    /// Add the target to the list of viewed targets (`history`, on by
    /// default).
    History,
    /// Stop any sound that is playing when the action runs (`endSnd`, off
    /// by default).
    EndSound,
}

impl Flag {
    /// The attribute's local name.
    pub(crate) fn local(self) -> &'static str {
        match self {
            Self::HighlightClick => "highlightClick",
            Self::History => "history",
            Self::EndSound => "endSnd",
        }
    }

    /// The value an absent attribute has.
    #[must_use]
    pub fn default_value(self) -> bool {
        matches!(self, Self::History)
    }
}

/// A WAV file to embed as an action's sound (`a:snd`), written by
/// `Edit::set_shape_action_sound`.
#[derive(Debug, Clone, Copy)]
pub struct SoundFile<'a> {
    /// The file's bytes: a RIFF WAVE file.
    pub data: &'a [u8],
    /// The sound's display name (`name`), such as `applause.wav`.
    pub name: &'a str,
}

/// The embedded sound of an action setting (`a:snd`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Sound {
    pub(super) relationship_id: String,
    pub(super) name: Option<String>,
    pub(super) target: Option<Target>,
}

impl Sound {
    /// Return the relationship ID of the audio part (`r:embed`).
    #[inline]
    #[must_use]
    pub fn relationship_id(&self) -> &str {
        &self.relationship_id
    }

    /// Return the stored display name, when present.
    #[inline]
    #[must_use]
    pub fn name(&self) -> Option<&str> {
        self.name.as_deref()
    }

    /// Return the declared relationship target, when the relationship and
    /// its part exist.
    #[inline]
    #[must_use]
    pub fn target(&self) -> Option<&Target> {
        self.target.as_ref()
    }
}

/// An inert `PowerPoint` click or hover action setting.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Setting {
    pub(super) slide_index: usize,
    pub(super) action_index: usize,
    pub(super) trigger: Trigger,
    pub(super) kind: Kind,
    pub(super) action: Option<String>,
    pub(super) relationship_id: Option<String>,
    pub(super) target: Option<Target>,
    pub(super) tooltip: Option<String>,
    pub(super) target_frame: Option<String>,
    pub(super) highlight_click: bool,
    pub(super) history: bool,
    pub(super) end_sound: bool,
    pub(super) sound: Option<Sound>,
}

impl Setting {
    /// Return the zero-based index of the slide that owns this setting.
    #[inline]
    #[must_use]
    pub fn slide_index(&self) -> usize {
        self.slide_index
    }

    /// Return the zero-based source-order index of this setting on the slide.
    #[inline]
    #[must_use]
    pub fn action_index(&self) -> usize {
        self.action_index
    }

    /// Return whether this setting is activated by click or hover.
    #[inline]
    #[must_use]
    pub fn trigger(&self) -> Trigger {
        self.trigger
    }

    /// Return the recognized action kind.
    #[inline]
    #[must_use]
    pub fn kind(&self) -> Kind {
        self.kind
    }

    /// Return the original stored action string, when present.
    #[inline]
    #[must_use]
    pub fn action(&self) -> Option<&str> {
        self.action.as_deref()
    }

    /// Return the optional relationship ID from the owning slide.
    #[inline]
    #[must_use]
    pub fn relationship_id(&self) -> Option<&str> {
        self.relationship_id.as_deref()
    }

    /// Return the declared relationship target, when present.
    #[inline]
    #[must_use]
    pub fn target(&self) -> Option<&Target> {
        self.target.as_ref()
    }

    /// Return the optional stored tooltip.
    #[inline]
    #[must_use]
    pub fn tooltip(&self) -> Option<&str> {
        self.tooltip.as_deref()
    }

    /// Return the optional stored target frame.
    #[inline]
    #[must_use]
    pub fn target_frame(&self) -> Option<&str> {
        self.target_frame.as_deref()
    }

    /// Return the value of an on/off setting, its schema default when the
    /// attribute is absent or not a boolean.
    #[inline]
    #[must_use]
    pub fn flag(&self, flag: Flag) -> bool {
        match flag {
            Flag::HighlightClick => self.highlight_click,
            Flag::History => self.history,
            Flag::EndSound => self.end_sound,
        }
    }

    /// Return the embedded sound, when the action has one.
    #[inline]
    #[must_use]
    pub fn sound(&self) -> Option<&Sound> {
        self.sound.as_ref()
    }
}

pub(super) fn classify(action: Option<&str>, has_relationship: bool) -> Kind {
    let Some(action) = action else {
        return if has_relationship {
            Kind::Hyperlink
        } else {
            Kind::None
        };
    };
    match action {
        "ppaction://hlinkfile" => Kind::File,
        "ppaction://hlinksldjump" => Kind::SlideJump,
        "ppaction://hlinkshowjump?jump=endshow" => Kind::SlideShowJump(Jump::EndShow),
        "ppaction://hlinkshowjump?jump=firstslide" => Kind::SlideShowJump(Jump::FirstSlide),
        "ppaction://hlinkshowjump?jump=lastslide" => Kind::SlideShowJump(Jump::LastSlide),
        "ppaction://hlinkshowjump?jump=lastslideviewed" => {
            Kind::SlideShowJump(Jump::LastSlideViewed)
        },
        "ppaction://hlinkshowjump?jump=nextslide" => Kind::SlideShowJump(Jump::NextSlide),
        "ppaction://hlinkshowjump?jump=previousslide" => Kind::SlideShowJump(Jump::PreviousSlide),
        "ppaction://program" => Kind::Program,
        "ppaction://media" => Kind::Media,
        action if action.starts_with("ppaction://customshow?id=") => action
            .strip_prefix("ppaction://customshow?id=")
            .and_then(|value| value.parse().ok())
            .map_or(Kind::Unknown, |id| Kind::CustomShow { id }),
        action if action.starts_with("ppaction://hlinkpres?slideindex=") => action
            .strip_prefix("ppaction://hlinkpres?slideindex=")
            .and_then(|value| value.parse().ok())
            .map_or(Kind::Unknown, |start_slide_index| Kind::Presentation {
                start_slide_index,
            }),
        action
            if action.starts_with("ppaction://macro?name=")
                && action
                    .strip_prefix("ppaction://macro?name=")
                    .is_some_and(|name| !name.is_empty()) =>
        {
            Kind::Macro
        },
        _ => Kind::Unknown,
    }
}
