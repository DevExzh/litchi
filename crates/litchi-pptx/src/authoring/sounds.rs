//! Shared slide-media resources and sound references for conversion.

use crate::media_parts::Data;
use std::collections::HashMap;

/// Embedded parts indexed by source name, and the actions referring to them.
#[derive(Debug, Default)]
pub struct MediaAssets {
    /// Each referenced resource is stored once, even across slides.
    pub parts: HashMap<String, Data>,
    /// Sound actions keyed by slide index and shape ID (zero for the slide).
    pub cues: HashMap<(usize, u32), Vec<SoundCue>>,
    /// Slide index and description of each frame with unmodeled playback settings.
    pub playback_losses: Vec<(usize, String)>,
}

/// One inert reference to an embedded sound.
#[derive(Debug)]
pub struct SoundCue {
    /// Trigger that owns the sound.
    pub trigger: SoundTrigger,
    /// Display name from the source.
    pub name: String,
    /// Name in the shared table, absent for unresolved or external references.
    pub target: Option<String>,
}

/// Where a sound is played.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SoundTrigger {
    /// A shape click.
    Click,
    /// Mouse over a shape.
    Hover,
    /// Slide transition.
    Transition {
        /// Repeat until the next sound.
        loop_sound: bool,
    },
    /// A trigger without a matching target operation, such as animation audio.
    Unsupported,
}
