//! WAV container and sample validation for both presentation converters.

use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};

pub(super) struct Wave {
    pub duration_ms: u32,
    known: bool,
}

impl Wave {
    pub(super) fn report(
        &self,
        name: &str,
        location: Location,
        recorder: &mut Recorder<'_>,
    ) -> Result<()> {
        if !self.known {
            recorder.degraded(
                Category::Media,
                location,
                Reason::UnmappedSourceItem {
                    name: format!("{name} (unverified WAV encoding)"),
                },
            )?;
        }
        Ok(())
    }
}

/// Check the RIFF chunk boundaries and find the sample data. Ancillary
/// chunks can occur before the format, between chunks and after the audio.
pub(super) fn inspect(bytes: &[u8]) -> Option<Wave> {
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
                let mut code = u16::from_le_bytes([chunk[0], chunk[1]]);
                let channels = u16::from_le_bytes([chunk[2], chunk[3]]);
                let rate = word(&chunk[4..])?;
                let byte_rate = word(&chunk[8..])?;
                let block = u16::from_le_bytes([chunk[12], chunk[13]]);
                if code == 0 || channels == 0 || rate == 0 || byte_rate == 0 || block == 0 {
                    return None;
                }
                if chunk.len() != 16 {
                    let extra = u16::from_le_bytes(chunk.get(16..18)?.try_into().ok()?);
                    if chunk.len() != 18 + usize::from(extra) {
                        return None;
                    }
                }
                let bits = u16::from_le_bytes([chunk[14], chunk[15]]);
                if code == 0xfffe {
                    // WAVEFORMATEXTENSIBLE has a 22-byte extension ending in
                    // the subformat GUID. Its first word holds the codec.
                    if chunk.len() < 40 {
                        return None;
                    }
                    code = u16::from_le_bytes([chunk[24], chunk[25]]);
                    let valid_bits = u16::from_le_bytes([chunk[18], chunk[19]]);
                    let mask = word(&chunk[20..])?;
                    let wave_guid = [0, 0, 0, 0, 16, 0, 128, 0, 0, 170, 0, 56, 155, 113];
                    if code == 0
                        || (mask != 0 && mask.count_ones() != u32::from(channels))
                        || (matches!(code, 1 | 3) && valid_bits > bits)
                        || (matches!(code, 1 | 3 | 6 | 7) && chunk[26..40] != wave_guid)
                    {
                        return None;
                    }
                }
                // A-law and mu-law each store one byte per channel per frame.
                let g711 = matches!(code, 6 | 7);
                let known = matches!(code, 1 | 3) || g711;
                if known
                    && ((g711 && bits != 8)
                        || (code == 3 && !matches!(bits, 32 | 64))
                        || channels.checked_mul(bits.div_ceil(8))? != block
                        || rate.checked_mul(u32::from(block))? != byte_rate)
                {
                    return None;
                }
                format = Some((byte_rate, block, known));
            },
            b"data" => {
                let (byte_rate, block, known) = format?;
                if samples.is_some()
                    || len == 0
                    || (known && !len.is_multiple_of(usize::from(block)))
                {
                    return None;
                }
                samples = Some(Wave {
                    duration_ms: u32::try_from(len as u64 * 1000 / u64::from(byte_rate)).ok()?,
                    known,
                });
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
