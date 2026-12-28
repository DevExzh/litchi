//! Resolve slide and interaction sounds through the same IDs as media frames.

use super::{Category, Host, Location, Reader, RecordType, Result};
use litchi_ppt::{Interaction, InteractionTrigger, Slide};
use litchi_pptx::authoring::{SoundCue, SoundTrigger};

impl Reader<'_, '_, '_> {
    pub(super) fn sound_name(&mut self, id: u32) -> String {
        if self.sounds.is_none() {
            self.sounds = self.presentation.sound_inventory().ok().flatten();
        }
        self.sounds
            .as_ref()
            .and_then(|collection| collection.get(id))
            .filter(|sound| !sound.name.is_empty())
            .map_or_else(|| format!("Sound {id}"), |sound| sound.name.clone())
    }

    pub(super) fn unsupported_sound(&mut self, id: u32, location: Location) -> Result<()> {
        let name = self.sound_name(id);
        self.recorder.unmapped(Category::Media, location, &name)
    }

    fn cue(
        &mut self,
        slide: usize,
        shape: u32,
        id: u32,
        trigger: SoundTrigger,
        location: Location,
    ) -> Result<()> {
        if trigger == SoundTrigger::Unsupported {
            return self.unsupported_sound(id, location);
        }
        let target = self.wave_part(id, location)?;
        let name = self.sound_name(id);
        if target.is_none() {
            return self.recorder.unmapped(Category::Media, location, &name);
        }
        self.media
            .cues
            .entry((slide, shape))
            .or_default()
            .push(SoundCue {
                trigger,
                name,
                target,
            });
        self.recorder.converted(Category::Media, 1);
        Ok(())
    }

    pub(super) fn shape_sounds(
        &mut self,
        actions: &[Interaction],
        host: Host,
        shape: u32,
        location: Location,
    ) -> Result<()> {
        for action in actions {
            if action.sound_id == 0 {
                continue;
            }
            if action.stop_sound
                || (action.trigger == InteractionTrigger::MouseOver
                    && action.action != litchi_ppt::InteractionAction::NoAction)
            {
                let name = self.sound_name(action.sound_id);
                self.recorder.unmapped(
                    Category::Media,
                    location,
                    &format!(
                        "{name} ({:?} {:?}, stop sound={})",
                        action.trigger, action.action, action.stop_sound
                    ),
                )?;
            }
            let trigger = match action.trigger {
                InteractionTrigger::Click => SoundTrigger::Click,
                InteractionTrigger::MouseOver => SoundTrigger::Hover,
            };
            if let Host::Slide(slide) = host {
                self.cue(slide, shape, action.sound_id, trigger, location)?;
            } else {
                self.cue(
                    0,
                    shape,
                    action.sound_id,
                    SoundTrigger::Unsupported,
                    location,
                )?;
            }
        }
        Ok(())
    }

    pub(super) fn slide_sounds(&mut self, slide: &Slide<'_>, index: usize) -> Result<()> {
        let location = Location::Slide { slide: index };
        if let Some(info) = slide.record().find_child(RecordType::SSSlideInfoAtom)
            && info.data.len() >= 12
            && info.data[10] & 16 != 0
        {
            let id = u32::from_le_bytes([info.data[4], info.data[5], info.data[6], info.data[7]]);
            self.cue(
                index,
                0,
                id,
                SoundTrigger::Transition {
                    loop_sound: info.data[10] & 64 != 0,
                },
                location,
            )?;
        }
        if let Ok(animations) = slide.animations() {
            for a in animations {
                if let Some(atom) = &a.animation.legacy_atom
                    && atom.has_sound
                    && atom.sound_id_ref != 0
                {
                    self.cue(
                        index,
                        0,
                        atom.sound_id_ref,
                        SoundTrigger::Unsupported,
                        location,
                    )?;
                }
            }
        }
        Ok(())
    }
}
