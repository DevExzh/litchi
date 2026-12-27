//! Register a PPTX audio part once, keeping a separate frame for each use.

use crate::report::{Reason, TargetLimit};
use litchi_ppt::external_media::{EmbeddedWav, Media, Object};
use litchi_ppt::sound_collection::MAX_SOUND_BYTES;
use litchi_ppt::writer::Builder;
use litchi_pptx::authoring::{MediaKind, OpaquePayload};
use litchi_pptx::media_parts::Data;
use std::collections::HashMap;

pub(super) struct Sounds<'a> {
    media: &'a HashMap<String, Data>,
    budget: usize,
    parts: HashMap<String, EmbeddedWav>,
    pub(super) bytes: usize,
}

impl<'a> Sounds<'a> {
    pub(super) fn new(media: &'a HashMap<String, Data>, budget: usize) -> Self {
        Self {
            media,
            budget,
            bytes: 0,
            parts: HashMap::new(),
        }
    }

    pub(super) fn frame(
        &mut self,
        builder: &mut Builder,
        payload: &OpaquePayload,
    ) -> Result<Object, Reason> {
        if payload.media_kind != Some(MediaKind::Audio)
            || !matches!(payload.content_type.as_str(), "audio/wav" | "audio/x-wav")
        {
            return Err(Reason::NotRepresentable);
        }
        let target = payload.target.as_deref().ok_or(Reason::UnreadableSource)?;
        let data = self
            .media
            .get(target)
            .ok_or(Reason::UnreadableSource)?
            .as_slice();
        if let Some(wave) = self.parts.get(target) {
            return Ok(Object::EmbeddedWav(*wave));
        }
        let total = self.bytes.saturating_add(data.len());
        check_size(data.len(), MAX_SOUND_BYTES)?;
        check_size(total, self.budget)?;
        let duration_ms = super::super::wave::duration(data).ok_or(Reason::UnreadableSource)?;
        let id = builder
            .add_embedded_sound("media.wav", data.to_vec())
            .map_err(|_| Reason::NotRepresentable)?;
        self.bytes = total;
        let wave = EmbeddedWav {
            media: Media {
                id: 1,
                loop_playback: false,
                rewind_after_playing: false,
                narration: false,
                unused: [0, 0],
            },
            sound_id: Some(id.get()),
            duration_ms,
        };
        self.parts.insert(target.to_owned(), wave);
        Ok(Object::EmbeddedWav(wave))
    }
}

fn check_size(size: usize, limit: usize) -> Result<(), Reason> {
    if size > limit {
        return Err(Reason::ExceedsTargetLimit {
            limit: TargetLimit::RecordSize,
            value: size as u64,
            maximum: limit as u64,
        });
    }
    Ok(())
}

/// PPT stores the two ends of each media anchor in signed eighths of a
/// point. Check the coordinates after rounding to the writer's whole points.
pub(super) fn fits_anchor(frame: &litchi_pptx::authoring::Xfrm) -> bool {
    fn fits(start: i64, length: i64) -> bool {
        let points = |v: i64| v.saturating_add(6350).div_euclid(12_700);
        let left = points(start);
        let right = left + points(length).max(1);
        length > 0 && left >= -4096 && right <= 4095
    }
    fits(frame.x, frame.cx) && fits(frame.y, frame.cy)
}
