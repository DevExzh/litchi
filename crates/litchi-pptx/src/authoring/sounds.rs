//! Shared slide-media resources and sound references for conversion.

use crate::media_parts::Data;
use std::collections::HashMap;

/// Embedded parts indexed by source name, and the actions referring to them.
#[derive(Debug, Default)]
pub struct MediaAssets {
    /// Screen tips for slide drawing clicks, independent of their destinations.
    pub screen_tips: HashMap<ClickSite, String>,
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

/// Where a click occurs on a slide. Shape and run clicks can coexist.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct ClickSite {
    /// Zero-based slide index.
    pub slide: usize,
    /// Drawing identifier in the slide tree.
    pub shape: u32,
    /// Zero-based row and column for a table cell.
    pub cell: Option<(usize, usize)>,
    /// Zero-based paragraph and run for a text link.
    pub run: Option<(usize, usize)>,
}

impl ClickSite {
    /// The click on the drawing itself.
    #[must_use]
    pub const fn shape(slide: usize, shape: u32) -> Self {
        Self {
            slide,
            shape,
            cell: None,
            run: None,
        }
    }
}
