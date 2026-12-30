//! Standalone BMP files for embedded device-independent bitmaps.

/// A BMP file of the packed device-independent bitmap `dib`: the 14-byte
/// `BITMAPFILEHEADER` in front of it.
pub(crate) fn bmp(dib: &[u8]) -> Option<Vec<u8>> {
    let read_u32 = |at: usize| {
        dib.get(at..at + 4)
            .and_then(|bytes| bytes.try_into().ok())
            .map(u32::from_le_bytes)
    };
    let header = read_u32(0)?;
    if header < 12 {
        return None;
    }
    let (bit_count, compression, used) = if header == 12 {
        // BITMAPCOREHEADER: 3-byte palette entries.
        (
            u32::from(u16::from_le_bytes(dib.get(10..12)?.try_into().ok()?)),
            0,
            0,
        )
    } else {
        (
            u32::from(u16::from_le_bytes(dib.get(14..16)?.try_into().ok()?)),
            read_u32(16)?,
            read_u32(32)?,
        )
    };
    let entries = if used != 0 {
        used
    } else if bit_count <= 8 {
        1u32.checked_shl(bit_count)?
    } else {
        0
    };
    let entry_size = if header == 12 { 3 } else { 4 };
    // BI_BITFIELDS with a BITMAPINFOHEADER: three colour masks follow it.
    let masks = if header == 40 && compression == 3 {
        12
    } else {
        0
    };
    let offset = 14u32
        .checked_add(header)?
        .checked_add(masks)?
        .checked_add(entries.checked_mul(entry_size)?)?;
    let total = u32::try_from(dib.len()).ok()?.checked_add(14)?;
    if offset > total {
        return None;
    }
    let mut bytes = Vec::new();
    bytes.try_reserve_exact(dib.len().checked_add(14)?).ok()?;
    bytes.extend_from_slice(b"BM");
    bytes.extend_from_slice(&total.to_le_bytes());
    bytes.extend_from_slice(&[0; 4]);
    bytes.extend_from_slice(&offset.to_le_bytes());
    bytes.extend_from_slice(dib);
    Some(bytes)
}
