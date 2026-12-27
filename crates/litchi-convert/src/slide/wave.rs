//! WAV container and sample validation for both presentation converters.

/// Check the RIFF chunk boundaries and find the sample data. Ancillary
/// chunks can occur before the format, between chunks and after the audio.
pub(super) fn duration(bytes: &[u8]) -> Option<u32> {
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
                if code == 0xfffe {
                    // WAVEFORMATEXTENSIBLE has a 22-byte extension ending in
                    // the subformat GUID. Its first word holds the codec.
                    if chunk.len() < 40 {
                        return None;
                    }
                    code = u16::from_le_bytes([chunk[24], chunk[25]]);
                    if code == 0 {
                        return None;
                    }
                }
                let linear = matches!(code, 1 | 3);
                if linear {
                    let bits = u16::from_le_bytes([chunk[14], chunk[15]]);
                    if (code == 3 && !matches!(bits, 32 | 64))
                        || channels.checked_mul(bits.div_ceil(8))? != block
                        || rate.checked_mul(u32::from(block))? != byte_rate
                    {
                        return None;
                    }
                }
                format = Some((byte_rate, block, linear));
            },
            b"data" => {
                let (byte_rate, block, linear) = format?;
                if samples.is_some()
                    || len == 0
                    || (linear && !len.is_multiple_of(usize::from(block)))
                {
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
