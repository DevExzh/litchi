//! Playback is shared between the document's media definition, the
//! picture's legacy animation and the slide's extended timing tree.
use super::model::Object;
use crate::animation::{
    ExtendedTimeNode as Node, TimeEffectNodeType, TimeModifier, TimeNodeBehavior,
    TimeNodeProperty as Property, TimeVisualElement,
};

/// The sound bytes or inert link of a slide media frame.
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum Source {
    /// The entire WAVE file. The presentation owns the samples.
    Wave(Vec<u8>),
    /// A movie file available to the PowerPoint viewer.
    Movie(String),
    /// An audio file available to the PowerPoint viewer.
    Audio(String),
}

/// Playback properties. Absent values leave existing settings alone.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Settings {
    pub auto_play: Option<bool>,
    /// Thousandths of a percent, from zero to 100,000.
    pub volume: Option<u32>,
    pub loop_playback: Option<bool>,
    pub rewind: Option<bool>,
    pub hide: Option<bool>,
    /// Number of slides to play across. Zero stops on slide advance.
    pub slides: Option<u16>,
    /// Request playback across slides while keeping any existing finite span.
    pub across: Option<bool>,
}

pub(crate) fn refers(target: &TimeVisualElement, id: u32) -> bool {
    matches!(target, TimeVisualElement::Shape { shape_id_ref, .. } if *shape_id_ref == id)
}

pub(crate) fn properties(node: &Node) -> &[Property] {
    node.properties.as_ref().map_or(&[], |p| &p.properties)
}

pub(crate) fn command(node: &Node, id: u32) -> bool {
    matches!(&node.behavior, Some(TimeNodeBehavior::Command(c)) if refers(&c.behavior.target,id))
        || node.children.iter().any(|n| command(n, id))
}

pub(crate) fn main_sequence(node: &Node) -> bool {
    properties(node).contains(&Property::EffectNodeType(TimeEffectNodeType::MainSequence))
}

// A play command in the main sequence can itself wait for a click.
// Interactive pause and stop actions never start a clip on slide entry.
pub(crate) fn automatic(node: &Node, id: u32) -> bool {
    if properties(node).contains(&Property::EffectNodeType(TimeEffectNodeType::ClickEffect)) {
        return false;
    }
    matches!(&node.behavior, Some(TimeNodeBehavior::Command(c))
        if refers(&c.behavior.target,id) && c.command.as_deref().is_some_and(|s| s=="play" || s.starts_with("playFrom(")))
        || node.children.iter().any(|n| automatic(n, id))
}

impl Object {
    /// File name of a linked movie or sound. Reading it never opens the file.
    #[must_use]
    pub fn path(&self) -> Option<&str> {
        match self {
            Self::Movie(m) => m.video.path.as_deref(),
            Self::LinkedAudio(a) => a.path.as_deref(),
            _ => None,
        }
    }

    /// Return the playback of the frame with this shape ID.
    ///
    /// # Errors
    /// Returns an error if the slide's animation records cannot be read.
    pub fn settings(
        &self,
        slide: &crate::slide::Slide<'_>,
        id: u32,
    ) -> crate::package::Result<Settings> {
        let flags = self.playback();
        let legacy = slide
            .animations()?
            .iter()
            .find(|a| a.shape_id == id)
            .and_then(|a| a.animation.legacy_atom.as_ref());
        let mut settings = Settings {
            auto_play: Some(legacy.is_some_and(|a| a.automatic && a.play)),
            volume: None,
            loop_playback: Some(flags.loop_playback),
            rewind: Some(flags.rewind_after_playing),
            hide: Some(legacy.is_some_and(|a| a.hide_while_not_playing)),
            slides: Some(legacy.map_or(0, |a| a.slide_count)),
            across: None,
        };
        if let Some(root) = slide
            .animation_extension()?
            .and_then(|a| a.time_node.as_ref())
        {
            // PowerPoint gives an automatic movie a second, interactive
            // sequence that pauses it on a click.
            let mut started = false;
            for n in &root.children {
                if command(n, id) {
                    started |= main_sequence(n) && automatic(n, id);
                    settings.auto_play = Some(started);
                }
                if !n.visual_target.as_ref().is_some_and(|v| refers(v, id)) {
                    continue;
                }
                for p in properties(n) {
                    match p {
                        Property::MediaVolume(v) if *v <= 1.0 => {
                            settings.volume = Some((v * 100_000.).round() as u32)
                        },
                        Property::HideWhenStopped(hide) => settings.hide = Some(*hide),
                        Property::SlideCount(n) => settings.slides = (*n).try_into().ok(),
                        _ => {},
                    }
                }
                for m in &n.modifiers {
                    if let TimeModifier::RepeatCount(count) = m {
                        settings.loop_playback = Some(*count == f32::MAX.to_bits());
                    }
                }
            }
        }
        settings.across = settings.slides.map(|n| n > 1);
        Ok(settings)
    }
}

impl Settings {
    pub(crate) fn resolve(&mut self, current: Self) {
        if let Some(across) = self.across {
            self.slides = if current.across == Some(across) {
                current.slides
            } else {
                Some(if across { 999 } else { 0 })
            };
        }
    }

    pub(crate) fn changes(self, old: Self) -> bool {
        self.auto_play.is_some() && self.auto_play != old.auto_play
            || self.volume.is_some() && self.volume != old.volume
            || self.loop_playback.is_some() && self.loop_playback != old.loop_playback
            || self.hide.is_some() && self.hide != old.hide
            || self.slides.is_some() && self.slides != old.slides
    }
}
