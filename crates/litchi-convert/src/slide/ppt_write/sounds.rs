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
        let duration_ms = duration(data).ok_or(Reason::UnreadableSource)?;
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

/// Check the RIFF chunk boundaries and find the sample data. Ancillary
/// chunks can occur before the format, between chunks and after the audio.
fn duration(bytes: &[u8]) -> Option<u32> {
    let word = |b: &[u8]| Some(u32::from_le_bytes(b.get(..4)?.try_into().ok()?));
    if bytes.get(..4)? != b"RIFF"
        || bytes.get(8..12)? != b"WAVE"
        || word(&bytes[4..])? as usize != bytes.len() - 8
    {
        return None;
    }
    let mut chunks = &bytes[12..];
    let mut format = None;
    let mut samples = None;
    while !chunks.is_empty() {
        let tag = chunks.get(..4)?;
        let len = word(&chunks[4..])? as usize;
        let (chunk, rest) = chunks[8..].split_at_checked(len)?;
        match tag {
            b"fmt " => {
                if format.is_some() || chunk.len() < 16 {
                    return None;
                }
                let code = u16::from_le_bytes([chunk[0], chunk[1]]);
                let channels = u16::from_le_bytes([chunk[2], chunk[3]]);
                let rate = word(&chunk[4..])?;
                let byte_rate = word(&chunk[8..])?;
                let block = u16::from_le_bytes([chunk[12], chunk[13]]);
                if code == 0 || channels == 0 || rate == 0 || byte_rate == 0 || block == 0 {
                    return None;
                }
                if matches!(code, 1 | 3) {
                    let bits = u16::from_le_bytes([chunk[14], chunk[15]]);
                    if channels.checked_mul(bits.div_ceil(8))? != block
                        || rate.checked_mul(u32::from(block))? != byte_rate
                    {
                        return None;
                    }
                }
                format = Some((byte_rate, block));
            },
            b"data" => {
                let (byte_rate, block) = format?;
                if samples.is_some() || len < usize::from(block) {
                    return None;
                }
                samples = Some(u32::try_from(len as u64 * 1000 / u64::from(byte_rate)).ok()?);
            },
            _ => {},
        }
        chunks = if rest.is_empty() {
            rest
        } else {
            rest.get(len % 2..)?
        };
    }
    samples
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
