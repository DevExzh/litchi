//! Attach a registered sound to a slide or ordinary drawing.

use super::{Builder, WriteError, codec};
use crate::{Interaction, InteractionAction, InteractionLinkTarget, InteractionTrigger};

impl Builder {
    /// Play an embedded sound on a shape action or, with no shape, on transition.
    /// Only a transition can repeat until the next sound.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing target or unregistered sound ID.
    pub fn attach_sound(
        &mut self,
        slide: usize,
        shape: Option<(usize, InteractionTrigger)>,
        sound: u32,
        loop_sound: bool,
    ) -> Result<(), WriteError> {
        let missing = || WriteError::InvalidData("unknown sound or playback target".into());
        if !self.sound_resources.contains_key(&sound) {
            return Err(missing());
        }
        let slide = self.slides.get_mut(slide).ok_or_else(missing)?;
        let Some((index, trigger)) = shape else {
            slide.transition.get_or_insert_default().loop_sound = loop_sound;
            slide.transition_sound = Some(sound);
            return Ok(());
        };
        let props = &mut slide.shapes.get_mut(index).ok_or_else(missing)?.properties;
        if let Some(id) = props.hyperlink_id.take()
            && let Some(link) = codec::interaction_for_hyperlink(id, &self.hyperlinks)
        {
            props.interactions.push(link);
        }
        if let Some(existing) = props.interactions.iter_mut().find(|a| a.trigger == trigger) {
            existing.sound_id = sound;
        } else {
            let mut action = Interaction::new(
                trigger,
                InteractionAction::NoAction,
                InteractionLinkTarget::Nil,
            );
            action.sound_id = sound;
            if trigger == InteractionTrigger::Click {
                props.interactions.insert(0, action);
            } else {
                props.interactions.push(action);
            }
        }
        Ok(())
    }
}
