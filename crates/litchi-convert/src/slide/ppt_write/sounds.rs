//! Plan shared sounds in first-use order before registering any audio.

use crate::error::Result;
use crate::report::{Category, Location, Recorder};
use litchi_ppt::InteractionTrigger;
use litchi_ppt::external_media::{EmbeddedWav, Media, Object};
use litchi_ppt::sound_collection::MAX_SOUND_BYTES;
use litchi_ppt::writer::{Builder, PictureId};
use litchi_pptx::authoring::Xfrm;
use litchi_pptx::authoring::{MediaAssets, SoundCue, SoundTrigger};
use std::collections::HashMap;

use super::{emu_to_points, write_error};

struct Playback {
    index: usize,
    slide: usize,
    shape: Option<(usize, InteractionTrigger)>,
    loop_sound: bool,
}

struct Resource<'a> {
    data: &'a [u8],
    name: String,
    location: Location,
    wave: super::super::wave::Wave,
    frames: usize,
    id: u32,
}

pub(super) struct Frame {
    pub slide: usize,
    pub rect: Xfrm,
    pub preview: Option<PictureId>,
    pub hidden: bool,
    pub position: litchi_ppt::writer::MediaPosition,
}

pub(super) struct Sounds<'a> {
    media: &'a MediaAssets,
    pending: HashMap<(usize, u32), Vec<SoundCue>>,
    index: HashMap<String, Option<usize>>,
    resources: Vec<Resource<'a>>,
    frames: Vec<(usize, Frame)>,
    cues: Vec<Playback>,
}

impl<'a> Sounds<'a> {
    pub(super) fn new(media: &'a mut MediaAssets) -> Self {
        Self {
            pending: std::mem::take(&mut media.cues),
            media,
            index: HashMap::new(),
            resources: Vec::new(),
            frames: Vec::new(),
            cues: Vec::new(),
        }
    }

    pub(super) fn reference(
        &mut self,
        target: &str,
        name: &str,
        location: Location,
        recorder: &mut Recorder<'_>,
    ) -> Result<Option<usize>> {
        // Cache failed validation too. Every owner needs its own finding, but
        // the shared part only needs to be checked once.
        let index = if let Some(&index) = self.index.get(target) {
            index
        } else {
            let data = self
                .media
                .parts
                .get(target)
                .map_or(&[][..], |part| part.as_slice());
            let index = super::super::wave::inspect(data).map(|wave| {
                let index = self.resources.len();
                self.resources.push(Resource {
                    data,
                    name: name.into(),
                    location,
                    wave,
                    frames: 0,
                    id: 0,
                });
                index
            });
            self.index.insert(target.into(), index);
            index
        };
        if index.is_none() {
            recorder.unmapped(Category::Media, location, &format!("{name} (invalid WAV)"))?;
        }
        Ok(index)
    }

    pub(super) fn frame(&mut self, index: usize, frame: Frame) {
        self.resources[index].frames += 1;
        self.frames.push((index, frame));
    }

    pub(super) fn has_action(&self, slide: usize, id: u32) -> bool {
        self.pending.contains_key(&(slide, id))
    }

    pub(super) fn actions(
        &mut self,
        slide: usize,
        id: u32,
        shape: Option<usize>,
        location: Location,
        recorder: &mut Recorder<'_>,
    ) -> Result<()> {
        if self.pending.is_empty() {
            return Ok(());
        }
        let Some(cues) = self.pending.remove(&(slide, id)) else {
            return Ok(());
        };
        for cue in cues {
            let owner = match (cue.trigger, shape) {
                (SoundTrigger::Click, Some(s)) => Some((s, InteractionTrigger::Click)),
                (SoundTrigger::Hover, Some(s)) => Some((s, InteractionTrigger::MouseOver)),
                (SoundTrigger::Transition { .. }, _) => None,
                _ => {
                    recorder.unmapped(Category::Media, location, &cue.name)?;
                    continue;
                },
            };
            let Some(key) = &cue.target else {
                recorder.unmapped(Category::Media, location, &cue.name)?;
                continue;
            };
            let Some(index) = self.reference(key, &cue.name, location, recorder)? else {
                continue;
            };
            self.cues.push(Playback {
                index,
                slide,
                shape: owner,
                loop_sound: matches!(cue.trigger, SoundTrigger::Transition { loop_sound: true }),
            });
        }
        Ok(())
    }

    pub(super) fn publish(
        &mut self,
        builder: &mut Builder,
        recorder: &mut Recorder<'_>,
    ) -> Result<()> {
        // An unreadable picture or another omitted drawing never reached actions().
        let mut missing: Vec<_> = self.pending.drain().collect();
        missing.sort_unstable_by_key(|(owner, _)| *owner);
        for ((slide, id), cues) in missing {
            for cue in cues {
                recorder.unmapped(
                    Category::Media,
                    Location::Slide { slide },
                    &format!("{} (shape {id})", cue.name),
                )?;
            }
        }
        if self.resources.is_empty() {
            return Ok(());
        }
        let mut sizes = Vec::new();
        for entry in &self.resources {
            if entry.data.len() <= MAX_SOUND_BYTES {
                sizes.push((entry.data.len(), entry.frames));
            }
        }
        let mut slots = builder.fitting_waves(&sizes).map_err(write_error)?;
        for entry in &mut self.resources {
            let loss = if entry.data.len() > MAX_SOUND_BYTES {
                "WAV exceeds 64 MiB"
            } else if slots == 0 {
                "PPT sound collection or document limit"
            } else {
                entry.wave.report(&entry.name, entry.location, recorder)?;
                slots -= 1;
                entry.id = builder
                    .add_embedded_sound("media.wav", entry.data.to_vec())
                    .map_err(write_error)?
                    .get();
                continue;
            };
            recorder.unmapped(
                Category::Media,
                entry.location,
                &format!("{} ({loss})", entry.name),
            )?;
        }
        for cue in &self.cues {
            let id = self.resources[cue.index].id;
            if id != 0 {
                builder
                    .attach_sound(cue.slide, cue.shape, id, cue.loop_sound)
                    .map_err(write_error)?;
                recorder.converted(Category::Media, 1);
            }
        }
        for (index, frame) in self.frames.drain(..) {
            let sound = &self.resources[index];
            if sound.id == 0 {
                continue;
            }
            let object = Object::EmbeddedWav(EmbeddedWav {
                media: Media {
                    id: 1,
                    loop_playback: false,
                    rewind_after_playing: false,
                    narration: false,
                    unused: [0, 0],
                },
                sound_id: Some(sound.id),
                duration_ms: sound.wave.duration_ms,
            });
            let rect = frame.rect;
            builder
                .add_external_media(
                    frame.slide,
                    emu_to_points(rect.x),
                    emu_to_points(rect.y),
                    emu_to_points(rect.cx).max(1),
                    emu_to_points(rect.cy).max(1),
                    object,
                )
                .map_err(write_error)?;
            builder
                .place_last_media(frame.slide, frame.position, frame.preview, frame.hidden)
                .map_err(write_error)?;
            recorder.converted(Category::Media, 1);
        }
        Ok(())
    }
}

/// PPT stores the two ends of each media anchor in signed eighths of a
/// point. Check the coordinates after rounding to the writer's whole points.
pub(super) fn fits_anchor(frame: &Xfrm) -> bool {
    fn fits(start: i64, length: i64) -> bool {
        let points = |v: i64| v.saturating_add(6350).div_euclid(12_700);
        let left = points(start);
        let right = left + points(length).max(1);
        length > 0 && left >= -4096 && right <= 4095
    }
    fits(frame.x, frame.cx) && fits(frame.y, frame.cy)
}
